// The phone's copy of the app (built by tools/build-engine.js; do not edit)
// The Google services the app's server code uses, made of plain JavaScript, so that the SAME code (all the .gs files) can run on the phone over the phone's own
// copy of the tables (see OFFLINE_REDESIGN_PLAN.md). Only what the code really uses is built. Nothing here talks to Google or to the network.
var __DEVICE__ = true; // server code may ask: typeof __DEVICE__ !== 'undefined'

var __LS = (function () {
  function LRange(sh, r, c, nr, nc) {
    this.sh = sh;
    this.r = r;
    this.c = c;
    this.nr = nr;
    this.nc = nc;
  }
  LRange.prototype.getValues = function () {
    var out = [];
    for (var i = 0; i < this.nr; i++) {
      var row = [];
      for (var j = 0; j < this.nc; j++) row.push(this.sh.cell(this.r + i, this.c + j));
      out.push(row);
    }
    return out;
  };
  LRange.prototype.setValues = function (v) {
    for (var i = 0; i < v.length; i++) for (var j = 0; j < v[i].length; j++) this.sh.set(this.r + i, this.c + j, v[i][j]);
    return this;
  };
  LRange.prototype.clearContent = function () {
    for (var i = 0; i < this.nr; i++) for (var j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, '');
    return this;
  };
  LRange.prototype.setNumberFormat = function () {
    return this;
  };
  LRange.prototype.setFontWeight = function () {
    return this;
  };

  // d[r - 1][c - 1] is the cell in row r, column c. lastRow is the last row with something in it (kept up to date as cells are set).
  function LSheet(name) {
    this.name = name;
    this.d = [];
    this.maxRows = 1000;
    this.maxCols = 26;
    this.lastRow = 0;
    this.stale = false;
    this.version = 0;
  }
  LSheet.prototype.cell = function (r, c) {
    var row = this.d[r - 1];
    if (!row) return '';
    var v = row[c - 1];
    return v === undefined ? '' : v;
  };
  LSheet.prototype.set = function (r, c, x) {
    var row = this.d[r - 1];
    if (!row) {
      row = [];
      this.d[r - 1] = row;
    }
    row[c - 1] = x;
    if (x !== '' && x !== undefined && x !== null) {
      if (r > this.lastRow) this.lastRow = r;
    } else if (r === this.lastRow) this.stale = true;
    this.version++;
  };
  LSheet.prototype.getLastRow = function () {
    if (this.stale) {
      var i = this.d.length;
      while (i > 0) {
        var row = this.d[i - 1];
        if (
          row &&
          row.some(function (v) {
            return v !== '' && v !== undefined && v !== null;
          })
        )
          break;
        i--;
      }
      this.lastRow = i;
      this.stale = false;
    }
    return this.lastRow;
  };
  LSheet.prototype.getMaxRows = function () {
    return this.maxRows;
  };
  LSheet.prototype.getMaxColumns = function () {
    return this.maxCols;
  };
  LSheet.prototype.insertColumnsAfter = function (pos, n) {
    this.maxCols += n;
  };
  LSheet.prototype.getRange = function (r, c, nr, nc) {
    nr = nr === undefined ? 1 : nr;
    nc = nc === undefined ? 1 : nc;
    if (r + nr - 1 > this.maxRows) this.maxRows = r + nr - 1 + 500; // (the copy on the phone has no limit of its own)
    if (c + nc - 1 > this.maxCols) throw new Error('The coordinates of the range are outside the dimensions of the sheet.');
    return new LRange(this, r, c, nr, nc);
  };
  LSheet.prototype.setFrozenRows = function () {};
  LSheet.prototype.deleteRow = function (r) {
    this.d.splice(r - 1, 1);
    this.stale = true;
    this.version++;
  };
  LSheet.prototype.deleteRows = function (from, n) {
    this.d.splice(from - 1, n);
    this.stale = true;
    this.version++;
  };
  // the copy kept on the phone: the header row, then the data rows
  LSheet.prototype.setHeaders = function (h) {
    this.d = [h.slice()];
    this.lastRow = 1;
    this.stale = false;
    this.maxCols = Math.max(this.maxCols, h.length);
    this.version++;
  };
  LSheet.prototype.importRows = function (headers, rows) {
    this.d = [headers.slice()];
    for (var i = 0; i < rows.length; i++) this.d.push(rows[i].slice());
    this.lastRow = this.d.length;
    this.stale = true;
    this.maxRows = Math.max(1000, this.d.length + 500);
    this.maxCols = Math.max(this.maxCols, headers.length);
    this.version++;
  };
  LSheet.prototype.exportRows = function (ncols) {
    var last = this.getLastRow(),
      out = [];
    for (var i = 1; i < last; i++) {
      var row = this.d[i] || [],
        o = new Array(ncols);
      for (var c = 0; c < ncols; c++) o[c] = row[c] === undefined ? '' : row[c];
      out.push(o);
    }
    return out;
  };

  function LSS() {
    this.sheets = [];
  }
  LSS.prototype.getId = function () {
    return 'device-copy';
  };
  LSS.prototype.getSheets = function () {
    return this.sheets;
  };
  LSS.prototype.getSheetByName = function (n) {
    for (var i = 0; i < this.sheets.length; i++) if (this.sheets[i].name === n) return this.sheets[i];
    return null;
  };
  LSS.prototype.insertSheet = function (n) {
    var s = new LSheet(n);
    this.sheets.push(s);
    return s;
  };
  return { LSheet: LSheet, LSS: LSS };
})();

var __SS = new __LS.LSS();
var __props = { SSID: 'device-copy' },
  __cache = {},
  __tz = 'Asia/Colombo';
var SpreadsheetApp = {
  getActiveSpreadsheet: function () {
    return __SS;
  },
  openById: function () {
    return __SS;
  }
};
var PropertiesService = {
  getScriptProperties: function () {
    return {
      getProperty: function (k) {
        return __props[k] === undefined ? null : __props[k];
      },
      setProperty: function (k, v) {
        __props[k] = String(v);
      }
    };
  }
};
var LockService = {
  getScriptLock: function () {
    return { waitLock: function () {}, releaseLock: function () {} };
  }
};
var CacheService = {
  getScriptCache: function () {
    return {
      get: function (k) {
        return __cache[k] === undefined ? null : __cache[k];
      },
      put: function (k, v) {
        __cache[k] = String(v);
      },
      remove: function (k) {
        delete __cache[k];
      }
    };
  }
};
var Session = {
  getScriptTimeZone: function () {
    return __tz;
  },
  getActiveUser: function () {
    return {
      getEmail: function () {
        return '';
      }
    };
  },
  getEffectiveUser: function () {
    return {
      getEmail: function () {
        return '';
      }
    };
  }
};
var __unavailable = function () {
  throw new Error('Not available on the phone.');
};
var __fmtDate = function (date, tz, pattern) {
  var parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: tz,
    hourCycle: 'h23',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit'
  })
    .formatToParts(date)
    .reduce(function (o, p) {
      o[p.type] = p.value;
      return o;
    }, {});
  return pattern
    .replace(/yyyy/g, parts.year)
    .replace(/MM/g, parts.month)
    .replace(/dd/g, parts.day)
    .replace(/HH/g, parts.hour)
    .replace(/mm/g, parts.minute)
    .replace(/ss/g, parts.second)
    .replace(/'/g, '');
};
var Utilities = {
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  getUuid: function () {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
      var r = (Math.random() * 16) | 0;
      return (c === 'x' ? r : (r & 3) | 8).toString(16);
    });
  },
  formatDate: __fmtDate,
  computeDigest: __unavailable,
  computeHmacSha256Signature: __unavailable,
  base64Encode: __unavailable,
  base64EncodeWebSafe: __unavailable
};
var Logger = {
  log: function () {}
};
var ContentService = {
  createTextOutput: function (t) {
    return {
      setMimeType: function () {
        return this;
      },
      getContent: function () {
        return t;
      }
    };
  },
  MimeType: { JSON: 'json' }
};

// ---- Auth.gs
/** Authentication, sessions and per-task authorisation. */

// ---------- password hashing (salted, iterated HMAC-SHA256 with a server-side pepper) ----------
function pepper_() {
  const p = PropertiesService.getScriptProperties().getProperty('PEPPER');
  if (!p) fail_('App is not set up. Run setupApp() once from the script editor.', 'NOT_SETUP');
  return p;
}
function hashWith_(pw, salt, iter) {
  const key = pepper_();
  let h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(salt + ':' + pw, key));
  for (let i = 1; i < iter; i++) {
    h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + ':' + salt, key));
  }
  return h;
}
function makeHash_(pw) {
  const salt = randomString_(16);
  return 'v1$' + PW_ITERATIONS + '$' + salt + '$' + hashWith_(pw, salt, PW_ITERATIONS);
}
function constEq_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
function verifyHash_(pw, stored) {
  const parts = String(stored || '').split('$');
  if (parts.length !== 4 || parts[0] !== 'v1') return false;
  return constEq_(hashWith_(pw, parts[2], parseInt(parts[1], 10)), parts[3]);
}
/** Spend the same time for unknown users so response time does not reveal which usernames exist. */
function dummyHash_() {
  hashWith_('x', 'dummysaltdummysalt', PW_ITERATIONS);
}

function checkPasswordPolicy_(pw, username, isAdminRole) {
  pw = String(pw || '');
  const min = isAdminRole ? 10 : 6;
  if (pw.length < min) fail_('Password must be at least ' + min + ' characters.', 'VALIDATION');
  if (pw.length > 100) fail_('Password is too long.', 'VALIDATION');
  if (username && pw.toLowerCase() === String(username).toLowerCase()) fail_('Password cannot be the same as the username.', 'VALIDATION');
}

// ---------- sessions (random token; only its hash is used as the cache key) ----------
function sessKey_(token) {
  return 'S_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
}
function createSession_(userId) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(sessKey_(token), JSON.stringify({ uid: userId }), SESSION_SECONDS);
  return token;
}
function destroySession_(token) {
  if (typeof token === 'string' && token.length === 64) CacheService.getScriptCache().remove(sessKey_(token));
}

/** Resolve a token to {user, role, tasks[], isAdmin}. Throws when invalid. A phone's long-lived key (dk_...) is accepted only inside the sync doors (Sync.gs sets DEVICE_AUTH_). */
function ctx_(token) {
  if (isDeviceKey_(token)) {
    if (!DEVICE_AUTH_) fail_('Please log in.', 'NO_SESSION');
    const c = ctxOfUser_(deviceUserId_(token), token);
    if (!c) fail_('This phone is no longer signed in. Please log in again.', 'DEVICE_REVOKED');
    return c;
  }
  if (typeof token !== 'string' || token.length !== 64) fail_('Please log in.', 'NO_SESSION');
  const raw = CacheService.getScriptCache().get(sessKey_(token));
  if (!raw) fail_('Your session has expired. Please log in again.', 'SESSION_EXPIRED');
  const c = ctxOfUser_(JSON.parse(raw).uid, token);
  if (!c) {
    destroySession_(token);
    fail_('Account is not active.', 'SESSION_EXPIRED');
  }
  return c;
}
/** The context of an account (no session involved): its row, its job role, the tasks it holds. null when the account is gone or inactive. The phone's copy of the app uses this too. */
function ctxOfUser_(uid, token) {
  const user = dbAll_(SHEETS.USERS).filter(function (u) {
    return u.user_id === uid;
  })[0];
  if (!user || !user.active) return null;
  let role = dbAll_(SHEETS.ROLES).filter(function (r) {
    return r.role_id === user.role_id;
  })[0];
  if (!role || !role.active) fail_('Your job role is not active. Contact the Admin.', 'FORBIDDEN');
  role = effectiveRole_(role); // a typed role (pilot, SD, field officer...) takes its tasks and field scope from its type
  const assignable = TASKS.map(function (t) {
    return t.id;
  });
  const held = String(role.tasks || '')
    .split(',')
    .map(function (s) {
      return s.trim();
    });
  // the old Foliar entries (division field officers) ended on 2026-12-14: a drone-scope role that held it now holds the Drone spray sheet, every other role loses it
  if (held.indexOf('foliar.report') >= 0 && (role.field_scope || '') === 'drone' && held.indexOf('foliar.drone') < 0) held.push('foliar.drone');
  const tasks = role.is_admin
    ? assignable
    : expandTasks_(held).filter(function (t) {
        return assignable.indexOf(t) >= 0;
      });
  // whoever holds the Drone spray sheet or Tomorrow's foliar spray may also release drone fields to the manual crew (no role needs editing)
  if (!role.is_admin && tasks.indexOf('foliar.release') < 0 && (tasks.indexOf('foliar.drone') >= 0 || tasks.indexOf('foliar.tomorrow') >= 0)) tasks.push('foliar.release');
  if (!role.is_admin && (role.field_scope || 'assigned') === 'assigned') // (the drone scope, the pilot, may hold them: the pilot's Home shows the day's results and the dashboard)
    WHOLE_ESTATE_TASKS.forEach(function (w) {
      const i = tasks.indexOf(w);
      if (i >= 0) tasks.splice(i, 1);
    }); // a limited role never sees the whole-estate screens
  if (!role.is_admin && tasks.indexOf('monitor.daily') >= 0 && tasks.indexOf('monitor.day') < 0) tasks.push('monitor.day'); // the Daily results screen goes with the Dashboard
  if (!role.is_admin && role.role_type === 'pilot') {
    const i = tasks.indexOf('monitor.daily'); // the drone pilot has no experiment dashboard (Pilot progress): only the Today of the drone spraying (decided 2026-12-21)
    if (i >= 0) tasks.splice(i, 1);
  }
  if (!role.is_admin && tasks.indexOf('plan.view') < 0 && (tasks.indexOf('foliar.drone') >= 0 || tasks.indexOf('foliar.manual') >= 0 || tasks.indexOf('pluck.entry') >= 0))
    tasks.push('plan.view'); // and see tomorrow's plan
  if (!role.is_admin && tasks.indexOf('monitor.status') < 0 && tasks.indexOf('foliar.manual') >= 0 && tasks.indexOf('division.home') >= 0)
    tasks.push('monitor.status'); // the Field Officer (manual spraying + division home) may look at the monitoring grids of the own division
  return { user: user, role: role, tasks: tasks, isAdmin: !!role.is_admin, token: token };
}

/** Require a valid session that holds at least one of the given tasks (any task if none given). */
function authz_(token, anyOf, allowMustChange) {
  const c = ctx_(token);
  if (c.user.must_change && !allowMustChange) fail_('You must change your password first.', 'PASSWORD_CHANGE_REQUIRED');
  if (anyOf && anyOf.length) {
    const ok = anyOf.some(function (t) {
      return c.tasks.indexOf(t) >= 0;
    });
    if (!ok) fail_('You do not have permission for this action.', 'FORBIDDEN');
  }
  return c;
}
function hasTask_(c, t) {
  return c.tasks.indexOf(t) >= 0;
}

function meOf_(c) {
  const estate = (dbAll_(SHEETS.ESTATE)[0] || {}).name || '';
  const metaById = {};
  TASKS.forEach(function (t) {
    metaById[t.id] = t;
  });
  return {
    user_id: c.user.user_id,
    username: c.user.username,
    display_name: c.user.display_name,
    role_name: c.role.role_name,
    role_type: c.isAdmin ? 'admin' : c.role.role_type || 'custom', // decides the Home layout (tiles for a pilot, an SD, a field officer; the plucking screen for an AFO)
    is_admin: c.isAdmin,
    must_change: !!c.user.must_change,
    field_scope: c.isAdmin ? 'all' : c.role.field_scope || 'assigned',
    tasks: c.tasks.map(function (id) {
      return { id: id, label: metaById[id].label, group: metaById[id].group };
    }),
    app_name: APP_NAME,
    version: APP_VERSION,
    today: todayStr_(),
    estate: estate
  };
}

// ---------- client API ----------
function api_login(username, password) {
  return wrap_(function () {
    const uname = String(username || '')
      .trim()
      .toLowerCase();
    const pw = String(password || '');
    if (!uname || !pw || uname.length > 50 || pw.length > 100) fail_('Invalid username or password.', 'LOGIN');
    const named = function (list) {
      return list.filter(function (u) {
        return u.username === uname;
      })[0];
    };
    const seen = named(dbAll_(SHEETS.USERS));
    const seenGood = seen ? verifyHash_(pw, seen.pw_hash) : (dummyHash_(), false); // the slow part: done before the lock, so logins do not queue behind each other
    const token = withLock_(function () {
      const user = named(dbAll_(SHEETS.USERS)); // read again under the lock: the counters must not be lost
      if (!user) {
        audit_(uname, 'LOGIN_FAIL', 'user', '', 'unknown username');
        fail_('Invalid username or password.', 'LOGIN');
      }
      const now = nowIso_();
      if (user.locked_until && user.locked_until > now) {
        audit_(uname, 'LOGIN_BLOCKED', 'user', user.user_id, 'locked');
        fail_('This account is temporarily locked after too many failed attempts. Try again later or ask the Admin to unlock it.', 'LOCKED');
      }
      const good = seen && seen.pw_hash === user.pw_hash ? seenGood : verifyHash_(pw, user.pw_hash); // (the password was changed in between: check it again)
      if (!good || !user.active) {
        const fails = (user.failed_count || 0) + 1;
        const patch = { failed_count: fails };
        if (fails >= LOGIN_MAX_FAILS) {
          patch.locked_until = Utilities.formatDate(new Date(Date.now() + LOGIN_LOCK_MINUTES * 60000), tz_(), "yyyy-MM-dd'T'HH:mm:ss");
          patch.failed_count = 0;
        }
        dbUpdate_(SHEETS.USERS, user._row, patch);
        audit_(uname, 'LOGIN_FAIL', 'user', user.user_id, good ? 'inactive' : 'bad password');
        fail_('Invalid username or password.', 'LOGIN');
      }
      dbUpdate_(SHEETS.USERS, user._row, { failed_count: 0, locked_until: '', last_login: now });
      audit_(uname, 'LOGIN', 'user', user.user_id, '');
      return createSession_(user.user_id);
    });
    return { token: token, me: meOf_(ctx_(token)) };
  });
}

function api_logout(token) {
  return wrap_(function () {
    destroySession_(token);
    return true;
  });
}

function api_me(token) {
  return wrap_(function () {
    return meOf_(authz_(token, null, true));
  });
}

function api_changePassword(token, oldPw, newPw) {
  return wrap_(function () {
    const c = authz_(token, null, true);
    return withLock_(function () {
      const user = dbAll_(SHEETS.USERS).filter(function (u) {
        return u.user_id === c.user.user_id;
      })[0];
      if (!verifyHash_(String(oldPw || ''), user.pw_hash)) fail_('Current password is incorrect.', 'VALIDATION');
      checkPasswordPolicy_(newPw, user.username, c.isAdmin);
      if (String(newPw) === String(oldPw)) fail_('New password must be different from the current one.', 'VALIDATION');
      dbUpdate_(SHEETS.USERS, user._row, { pw_hash: makeHash_(String(newPw)), must_change: false, updated_at: nowIso_() });
      audit_(user.username, 'PASSWORD_CHANGE', 'user', user.user_id, '');
      return meOf_(ctx_(token));
    });
  });
}

// ---- Config.gs
/**
 * CAFT Foliar Spray Experiment - configuration: sheet schemas, task registry, parameter registry.
 * Every user-facing feature is a TASK. A job ROLE is a set of tasks plus a field scope. Admin has everything.
 */
const APP_NAME = 'CAFT Foliar Spray Experiment';
const APP_VERSION = '0.2.0';

const SHEETS = {
  USERS: 'Users',
  ROLES: 'Roles',
  ESTATE: 'Estate',
  DIVISIONS: 'Divisions',
  FIELDS: 'Fields',
  PARAMS: 'Parameters',
  SPRAY: 'SprayRecords',
  SPRAY_EVENTS: 'SprayEvents',
  LEAF: 'LeafRecords',
  AUDIT: 'Audit',
  PLANS: 'FoliarPlans',
  TEMPLATE: 'FoliarTemplate',
  STAMPS: 'FoliarStamps',
  CHANGES: 'Changes',
  DEVICES: 'Devices',
  OPLOG: 'OpLog',
  DRONE_DAYS: 'DroneDays',
  MANUAL_PLAN: 'ManualPlan',
  PLUCK_PLAN: 'PluckPlan',
  HAND_PLAN: 'HandPlan',
  FIELD_RELEASE: 'FieldRelease',
  MIRROR_OUTBOX: 'MirrorOutbox',
  ARCHIVE_INDEX: 'ArchiveIndex'
};

const SCHEMA = {
  Users: [
    'user_id',
    'username',
    'display_name',
    'role_id',
    'pw_hash',
    'active',
    'must_change',
    'failed_count',
    'locked_until',
    'last_login',
    'created_at',
    'created_by',
    'updated_at',
    'default_username',
    'prev_usernames',
    'division_ids'
  ], // division_ids: whole divisions this account is responsible for (comma list)
  Roles: ['role_id', 'role_name', 'description', 'tasks', 'field_scope', 'is_admin', 'active', 'created_at', 'updated_at', 'role_type'],
  Estate: ['estate_id', 'name', 'created_at'],
  Divisions: ['division_id', 'name', 'seq', 'active', 'created_at'],
  Fields: [
    'field_id',
    'division_id',
    'seq',
    'code',
    'name',
    'area_ha',
    'last_prune_date',
    'tea_type',
    'method',
    'afo_user_id',
    'active',
    'created_at',
    'updated_at',
    'drone_ha',
    'sample'
  ], // sample: TRUE on the ONE field of its division picked for the yield sample (its drone part and its manual part each hold a 1 ha plot whose green leaf is weighed); see Estate.gs api_setSampleField
  Parameters: ['param_id', 'key', 'value', 'effective_from', 'note', 'set_by', 'set_at', 'effective_to'], // effective_to: the last day the value applies (blank = until a later entry takes over)
  SprayRecords: [
    'record_id',
    'date',
    'field_id',
    'method',
    'prune_date',
    'start_time',
    'end_time',
    'hours',
    'units',
    'area_ha',
    'flags',
    'status',
    'void_reason',
    'entered_by',
    'entered_at',
    'edited_by',
    'edited_at',
    'event_id',
    'kg_applied',
    'pct_total',
    'zinc_kg',
    'epsom_kg',
    'wuxal_kg',
    'fourth_name',
    'fourth_kg'
  ], // the last five: this field's share of the event's four compounds (blank on an older event that recorded one total kg)
  // one row per spray EVENT (one mix of foliar applied by one crew); its fields are the SprayRecords rows with the same event_id
  SprayEvents: [
    'event_id',
    'date',
    'method',
    'kg_applied',
    'men',
    'drones',
    'start_time',
    'end_time',
    'hours',
    'total_ha',
    'flags',
    'status',
    'void_reason',
    'entered_by',
    'entered_at',
    'edited_by',
    'edited_at',
    'zinc_kg',
    'epsom_kg',
    'wuxal_kg',
    'fourth_name',
    'fourth_kg',
    'plan_id',
    'helpers',
    'km',
    'block'
  ], // block: Morning or Evening for an event of the Drone sheet (blank for a Manual event and for an older Drone event); helpers + km: a Drone event only (EPP helpers who went with the drone, km driven by our vehicle); kg_applied = the sum of the four compounds; blank compounds = an older event that recorded one total kg
  // the foliar plan: what is mixed for ONE hectare, from an effective date on (Zinc, Epsom salt, Wuxal and Urea or T65)
  // the monthly drone spray schedule (the plan file): one row per planned block of one field's drone part: which weekday (1 = Monday), which week of the month (1st, 2nd ... occurrence of that weekday), morning or evening, how many ha
  FoliarTemplate: ['slot_id', 'field_id', 'part', 'weekday', 'week_no', 'half', 'ha', 'status'],
  // the schedule of ONE month: a copy of the template made when the month is first opened; a stamp is dragged to another day / half-day by people with the scheduling task
  FoliarStamps: [
    'stamp_id',
    'month',
    'field_id',
    'part',
    'ha',
    'date',
    'half',
    'orig_date',
    'orig_half',
    'template_id',
    'status',
    'moved_by',
    'moved_at',
    'created_at'
  ],
  FoliarPlans: [
    'plan_id',
    'effective_from',
    'zinc_kg_ha',
    'epsom_kg_ha',
    'wuxal_kg_ha',
    'fourth_name',
    'fourth_kg_ha',
    'note',
    'status',
    'set_by',
    'set_at',
    'void_reason',
    'voided_by',
    'voided_at'
  ],
  // one row per drone spray day with what the office knows about the day: distance driven by the vehicle that took the drone team, and the number of EPP helpers when it is not the usual
  // the manual spraying the SD planned for a day (Tomorrow's spray): one row per field and day, ha of the manual part
  ManualPlan: ['plan_id', 'date', 'field_id', 'ha', 'status', 'created_by', 'created_at'],
  // the plucking the SD planned for a day (Tomorrow's plan): one row per field, part (Drone / Manual) and day, ha to pluck
  PluckPlan: ['plan_id', 'date', 'field_id', 'part', 'ha', 'status', 'created_by', 'created_at'],
  // the fields of tomorrow's plan that a PERSON planned by hand (Operation monitoring popup, or Save field in the Tomorrow table): the system plan never changes or drops them
  HandPlan: ['hand_id', 'date', 'field_id', 'status', 'created_by', 'created_at'],
  // drone fields released to the manual crew (the drone cannot spray: rain, a fault): one row per field and period; the field officer may then record the spraying of its DRONE part for those days
  FieldRelease: ['release_id', 'field_id', 'date_from', 'date_to', 'status', 'released_by', 'released_at', 'note'],
  DroneDays: ['day_id', 'date', 'km', 'workers', 'note', 'status', 'entered_by', 'entered_at', 'edited_by', 'edited_at'],
  LeafRecords: [
    'record_id',
    'date',
    'field_id',
    'method',
    'prune_date',
    'kg',
    'area_ha',
    'flags',
    'status',
    'void_reason',
    'entered_by',
    'entered_at',
    'edited_by',
    'edited_at'
  ],
  Audit: ['ts', 'user', 'action', 'entity', 'entity_id', 'details'],
  // the change feed the phones read (see Sync.gs): one row per row written in a synced table; at = milliseconds, op = u (added or changed) | d (deleted)
  Changes: ['at', 'table', 'key', 'op'],
  // one row per phone that holds a copy of the data: only a hash of its long-lived key is kept
  Devices: ['device_id', 'key_hash', 'user_id', 'label', 'created_at', 'last_used', 'expires', 'revoked'],
  // the operations phones sent (see api_submitOp): an operation that arrives twice is done once
  OpLog: ['op_id', 'fn', 'user_id', 'result', 'at'],
  // the backup mirror (Mirror.gs): every row written waits here until the timer has put it in the backup sheet
  MirrorOutbox: ['noted_at', 'op', 'tab', 'key', 'json', 'fp'],
  // the archive (Archive.gs): one line per archived month file
  ArchiveIndex: ['table', 'period', 'file_id', 'rows', 'digest', 'archived_at']
};

// Columns stored as numbers / booleans. Every other column is formatted as plain text in the sheet.
const NUMERIC_COLS = [
  'km',
  'workers',
  'helpers',
  'seq',
  'area_ha',
  'hours',
  'units',
  'kg',
  'failed_count',
  'kg_applied',
  'men',
  'drones',
  'total_ha',
  'pct_total',
  'drone_ha',
  'zinc_kg',
  'epsom_kg',
  'wuxal_kg',
  'fourth_kg',
  'zinc_kg_ha',
  'epsom_kg_ha',
  'wuxal_kg_ha',
  'fourth_kg_ha',
  'weekday',
  'week_no',
  'ha',
  'at'
];
/** Starting password for every non-Admin account (new, seeded or reset). The user must choose their own at first login. */
const DEFAULT_PASSWORD = '1111';
const BOOL_COLS = ['active', 'must_change', 'is_admin', 'sample'];
const DATE_COLS = ['date', 'effective_from', 'effective_to', 'last_prune_date', 'prune_date', 'orig_date', 'date_from', 'date_to'];
const TIME_COLS = ['start_time', 'end_time'];

const METHODS = ['Drone', 'Manual'];
/** The foliar is a mix of four compounds in water. Zinc, Epsom salt and Wuxal are always in it; the fourth is Urea or T65, depending on the month. */
const MIX_FIXED = [
  { key: 'zinc', name: 'Zinc' },
  { key: 'epsom', name: 'Epsom salt' },
  { key: 'wuxal', name: 'Wuxal' }
];
const FOURTH_COMPOUNDS = ['Urea', 'T65'];
/** The price parameter of each compound. */
const COMPOUND_PRICE_KEY = {
  Zinc: 'price_zinc_per_kg',
  'Epsom salt': 'price_epsom_per_kg',
  Wuxal: 'price_wuxal_per_kg',
  Urea: 'price_urea_per_kg',
  T65: 'price_t65_per_kg'
};
/** A field is sprayed by drone on part of it (Fields.drone_ha) and by hand on the rest. Its class: Drone (all drone), Manual (none by drone) or Mixed. */
const FIELD_METHODS = ['Drone', 'Manual', 'Mixed'];
const TEA_TYPES = ['VP', 'SD'];
/** Who a role can record for: assigned = fields assigned to that user; drone = every field with a drone part; all = every field. */
const FIELD_SCOPES = ['assigned', 'drone', 'all'];

/** Task registry. sensitive:true = only an Admin can grant it. */
const TASKS = [
  {
    id: 'foliar.plan',
    group: 'Data entry',
    label: 'Foliar planning',
    desc: 'Set what is mixed for one hectare (kg of Zinc, Epsom salt, Wuxal and Urea or T65) and from which date it applies. The Foliar entries then suggests the kg of each compound from the hectares sprayed.'
  },
  {
    id: 'foliar.calendar',
    group: 'Data entry',
    label: 'Foliar calendar',
    desc: "See the month's drone spray plan as a calendar of stamps: grey = planned, green = sprayed, red = planned day passed and not sprayed."
  },
  {
    id: 'foliar.schedule',
    group: 'Data entry',
    label: 'Foliar scheduling',
    desc: "Edit the month's drone spray plan: drag a grey or red stamp to another day (morning or evening). Includes seeing the calendar."
  },
  {
    id: 'foliar.tomorrow',
    group: 'Data entry',
    label: "Tomorrow's plan",
    desc: "Plan tomorrow's drone (morning, evening) and manual foliar spraying: the fields plucked in the last days that are not completely sprayed this month are shown division by division with their plucking and spraying progress. Submitting overrides the default plan for tomorrow."
  },
  {
    id: 'foliar.release',
    group: 'Data entry',
    label: 'Release drone fields',
    desc: "When the drone cannot spray (heavy rain, a technical fault): hand drone fields over to the manual crew for a day or a period (tomorrow by default). The field officer of the division can then enter the spraying of those fields' drone part as a manual crew entry. The lock returns by itself when the period ends. Included with the Drone spray sheet and Tomorrow's foliar spray."
  },
  {
    id: 'foliar.future',
    group: 'Data entry',
    label: 'Foliar plan of coming days',
    desc: "On the Foliar entries, look ahead: choose a coming day and see the drone spray blocks planned for it (for the fields in the role's scope). Recording still opens only on the day. Included with Foliar calendar and Foliar scheduling."
  },
  {
    id: 'foliar.move',
    group: 'Data entry',
    label: 'Move foliar blocks',
    desc: 'On the Foliar entries, move a delayed or planned drone spray block to today or to a later day (the same weekday of a coming week), by drag and drop or by tapping. The change shows on the foliar calendar too. Without it a person sees the delayed blocks but cannot move them. Included with Foliar scheduling.'
  },
  {
    id: 'foliar.drone',
    group: 'Data entry',
    label: 'Drone spray sheet',
    desc: "Enter the day's drone spraying for the WHOLE estate on one sheet: the drones used, the kilometres driven and our helpers once for the day, then a Morning and an Evening block (start and end time, the drone fields sprayed and the hectares of each), and the foliar material of the day at the bottom. Give it to ONE person (the drone pilot). Includes seeing the foliar plan."
  },
  {
    id: 'foliar.manual',
    group: 'Data entry',
    label: 'Manual spray events',
    desc: "Enter the day's manual spraying for the fields in the role's scope (a Field Officer: the fields of their division): one event for each crew (men, time taken, the fields and the hectares of each, the compounds used). Includes seeing the foliar plan."
  },
  {
    id: 'division.home',
    group: 'Data entry',
    label: 'Division home',
    desc: "A home dashboard for the fields in the role's scope: for any chosen day the plucking (fields, ha, weight) and the manual and drone spraying (area, crew, drones, kilometres, chemicals), totals and field by field."
  },
  {
    id: 'pluck.entry',
    group: 'Data entry',
    label: 'Plucking entries',
    desc: "Data entry: enter green leaf weight and plucked area for the fields in the role's field scope."
  },
  {
    id: 'plan.view',
    group: 'Data entry',
    label: "Tomorrow's plan",
    auto: true,
    desc: "The plan the SD saved for tomorrow, for the fields and divisions of the role (plucking for AFOs, foliar and plucking for Field Officers, the drone foliar blocks for pilots). Given automatically to every role that can enter foliar spray or plucking."
  },
  {
    id: 'monitor.status',
    group: 'Data entry',
    label: 'Plucking and foliar monitoring (view)',
    auto: true,
    desc: "The Plucking monitoring and Foliar monitoring grids, to LOOK at: the fields of the role (green on track, yellow warning, red out of hand) and, on tapping a field, why. No planning from them. Given automatically to every role that enters the manual spraying of a division (the Field Officer)."
  },
  {
    id: 'monitor.daily',
    group: 'Monitoring',
    label: 'Dashboard',
    wholeEstate: true,
    desc: 'The research dashboard: cost, labour and yield of drone against manual spraying over time, and a simulator of what using the drone on a chosen area would mean. It uses wages and prices of the whole estate, so only a role that can see every field can have it.'
  },
  {
    id: 'monitor.day',
    group: 'Monitoring',
    label: 'Today',
    wholeEstate: true,
    auto: true,
    desc: "One day of the operation, drone beside manual: fields and hectares plucked, the yield, the fields and hectares sprayed, and the day's cost, man-hours and material per hectare. Given automatically to every role that has the Dashboard."
  },
  { id: 'records.manage', group: 'Administration', label: 'Records', desc: 'See every spray and plucking record; edit or void any of them.' },
  {
    id: 'estate.manage',
    group: 'Administration',
    label: 'Estate setup',
    desc: "Create the estate, divisions and fields and set each field's details."
  },
  {
    id: 'params.manage',
    group: 'Administration',
    label: 'Parameters and rates',
    desc: 'Drone, manual and foliar material cost settings, plucking norm, made tea outturn and NSA, experiment windows and entry limits.'
  },
  { id: 'users.manage', group: 'Administration', label: 'Users', sensitive: true, desc: 'Create users, assign fields to AFOs, reset passwords.' },
  {
    id: 'roles.manage',
    group: 'Administration',
    label: 'Job roles',
    sensitive: true,
    desc: 'Create job roles and choose which tasks each role can use.'
  },
  { id: 'audit.view', group: 'Administration', label: 'Audit log', desc: 'View the log of who changed what and when.' }
];

/** Tasks that are about the whole estate: a job role that is limited to some fields (scope assigned or drone) cannot hold them, and an account never gets them even if an old role still lists them. */
const WHOLE_ESTATE_TASKS = ['monitor.daily', 'monitor.day'];

/** Old task ids and what they became: Monitoring was once ONE task ('dashboard.view') and then Operation monitoring + Experiment monitoring; both screens were removed on 2026-12-06 and the one monitoring
 *  screen is now Operation details ('monitor.daily'). The Foliar spray screen ('spray.entry') was merged into the Foliar entries on 2026-12-06, so a role that held it now holds 'foliar.report'. The Drone days screen ('cost.dronedays') was removed on 2026-12-06: the field officer's drone entry now carries the helpers and kilometres. A role that held the whole-estate Experiment monitoring (or the old single task) keeps a monitoring screen; Operation monitoring is simply gone. */
const LEGACY_TASKS = {
  'dashboard.view': ['monitor.daily'],
  'monitor.experiment': ['monitor.daily'],
  'monitor.operation': [],
  'spray.entry': [],
  'foliar.report': [], // the Foliar entries of the division field officers were replaced on 2026-12-14 by the Drone spray sheet and the Manual spray events (one person each); a drone-scope role is given the sheet at read time (Auth.gs)
  'cost.dronedays': [],
  'history.view': [] // the Field history screen was removed on 2026-12-21 at the user's request: a role that held it simply loses it
};
/** A list of task ids with every old id replaced by the tasks it became, no duplicates, order kept. */
function expandTasks_(list) {
  const out = [];
  (list || []).forEach(function (t) {
    (LEGACY_TASKS[t] || [t]).forEach(function (x) {
      if (out.indexOf(x) < 0) out.push(x);
    });
  });
  return out;
}

/** Parameter registry. dated:true = value has an effective-from date (rates); false = latest value wins. */
const PARAMS = [
  // --- Drone spray cost calculation (dated): only what concerns drone spraying
  {
    key: 'drone_rate_per_ha',
    label: 'Drone cost per ha',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'LKR/ha',
    def: 0,
    min: 0,
    dated: true,
    help: 'What the drone charges for one hectare sprayed (pilot and machine included). The cost of a drone spray = hectares sprayed x this rate.'
  },
  {
    key: 'cd_km_per_l',
    label: 'Fuel consumption of the vehicle',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'km/litre',
    def: 0,
    min: 0,
    dated: true,
    help: 'Kilometres the vehicle that takes the drone team drives on one litre.'
  },
  {
    key: 'cd_fuel_price',
    label: 'Fuel price',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'LKR/litre',
    def: 0,
    min: 0,
    dated: true,
    help: 'Fuel cost of a drone day = km driven / km per litre x this price.'
  },
  {
    key: 'cd_helper_wage',
    label: 'Mixing and helping worker: daily wage',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'LKR/day',
    def: 0,
    min: 0,
    dated: true,
    help: 'What one EPP worker who goes with the drone team (mixing and helping) is paid for a drone day. The number of helpers and the km driven are entered by the Field Officer in the drone report.'
  },
  {
    key: 'cd_workers',
    label: 'Fallback: helpers with the drone team',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'people',
    def: 1,
    min: 0,
    dated: true,
    help: 'Used only for a drone day whose report does not say how many helpers went.'
  },
  {
    key: 'cd_default_km',
    label: 'Fallback: usual distance of the vehicle',
    group: 'Drone spray cost calculation',
    type: 'number',
    unit: 'km',
    def: 0,
    min: 0,
    dated: true,
    help: 'Used only for a drone day whose report does not give the km driven (such a day is marked as an estimate).'
  },
  // --- Manual spray cost calculation (dated): only what concerns manual spraying
  {
    key: 'cm_wage_day',
    label: 'Daily wage of one worker',
    group: 'Manual spray cost calculation',
    type: 'number',
    unit: 'LKR/day',
    def: 0,
    min: 0,
    dated: true,
    help: 'Paid to a worker who completes the area below, whatever the hours. A worker who covers less is paid in proportion (half the area, half the wage).'
  },
  {
    key: 'cm_norm_ha',
    label: 'Area a worker must complete to earn the daily wage',
    group: 'Manual spray cost calculation',
    type: 'number',
    unit: 'ha',
    def: 0.5,
    min: 0.01,
    dated: true,
    help: 'The Elpitiya norm: 2 workers for 1 ha, so each worker covers 0.5 ha for the daily wage.'
  },
  {
    key: 'cm_extra_block_ha',
    label: 'Overtime: size of one extra block of area',
    group: 'Manual spray cost calculation',
    type: 'number',
    unit: 'ha',
    def: 0.5,
    min: 0.01,
    dated: true,
    help: 'After the norm area, a worker who keeps working is paid for every further block of this size.'
  },
  {
    key: 'cm_extra_block_pay',
    label: 'Overtime: pay for each extra block',
    group: 'Manual spray cost calculation',
    type: 'number',
    unit: 'LKR',
    def: 0,
    min: 0,
    dated: true,
    help: 'Paid for every extra block after the norm (1,500 for every extra 0.5 ha). A part of a block is paid in proportion: 0.7 ha beyond the norm = 0.7 / 0.5 x 1,500 = 2,100.'
  },
  // --- Foliar spray material cost calculation (dated): common to both methods
  {
    key: 'price_zinc_per_kg',
    label: 'Zinc price per kg',
    group: 'Foliar spray material cost calculation',
    type: 'number',
    unit: 'LKR/kg',
    def: 0,
    min: 0,
    dated: true,
    help: 'What one kg of Zinc costs. The foliar cost of a spray event is the kg of each of its four compounds x the price of that compound on the day of the spray.'
  },
  {
    key: 'price_epsom_per_kg',
    label: 'Epsom salt price per kg',
    group: 'Foliar spray material cost calculation',
    type: 'number',
    unit: 'LKR/kg',
    def: 0,
    min: 0,
    dated: true
  },
  {
    key: 'price_wuxal_per_kg',
    label: 'Wuxal price per kg',
    group: 'Foliar spray material cost calculation',
    type: 'number',
    unit: 'LKR/kg',
    def: 0,
    min: 0,
    dated: true
  },
  {
    key: 'price_urea_per_kg',
    label: 'Urea price per kg',
    group: 'Foliar spray material cost calculation',
    type: 'number',
    unit: 'LKR/kg',
    def: 0,
    min: 0,
    dated: true
  },
  {
    key: 'price_t65_per_kg',
    label: 'T65 price per kg',
    group: 'Foliar spray material cost calculation',
    type: 'number',
    unit: 'LKR/kg',
    def: 0,
    min: 0,
    dated: true
  },
  // --- Other parameters (dated): green leaf and made tea
  {
    key: 'lf_kg_per_worker',
    label: 'Plucking norm: green leaf one worker plucks in a day',
    group: 'Other parameters',
    type: 'number',
    unit: 'kg/day',
    def: 20,
    min: 0,
    dated: true,
    help: 'The norm used for the green leaf capacity that workers freed from spraying could add.'
  },
  {
    key: 'mt_outturn',
    label: 'Made tea outturn',
    group: 'Other parameters',
    type: 'number',
    unit: 'kg made tea per kg green leaf',
    def: 0.24,
    min: 0.01,
    max: 1,
    dated: true,
    help: 'How much made tea 1 kg of green leaf makes: 0.24 means 100 kg of green leaf make 24 kg of made tea. With the NSA below it gives the value of green leaf.'
  },
  {
    key: 'nsa_per_kg',
    label: 'NSA: value of 1 kg of made tea',
    group: 'Other parameters',
    type: 'number',
    unit: 'LKR/kg',
    def: 1200,
    min: 0,
    dated: true,
    help: 'Net sale average: what 1 kg of made tea is worth. Green leaf is valued at outturn x NSA per kg (0.24 x 1,200 = 288 LKR per kg of green leaf).'
  },
  // --- the operating settings (not cost settings)
  {
    key: 'pluck_target_gap_days',
    label: 'Plucking round target gap (days between the first days of two rounds)',
    group: 'Monitoring',
    type: 'number',
    unit: 'days',
    def: 7,
    min: 1,
    max: 60,
    dated: false,
    help: 'On the Plucking rounds screen a gap longer than this is shown red, with the days beyond it.'
  },
  {
    key: 'spray_target_gap_days',
    label: 'Foliar round target gap (days between the first days of two rounds)',
    group: 'Monitoring',
    type: 'number',
    unit: 'days',
    def: 30,
    min: 1,
    max: 120,
    dated: false,
    help: 'On the Foliar rounds screen a gap longer than this is shown red, with the days beyond it.'
  },
  {
    key: 'spray_round_reset_days',
    label: 'Foliar: days allowed between two spray events of the same round',
    group: 'Monitoring',
    type: 'number',
    unit: 'days',
    def: 28,
    min: 1,
    max: 120,
    dated: false,
    help: 'The drone plan is monthly and a part that was not finished is sprayed on a later week, so a round stays open for a month. Spray events on the same part of a field that are this many days apart or less belong to the same round. The next event more than this many days after the last one starts a NEW round, and a round not finished by then stays unfinished (the app card starts again from 0%).'
  },
  {
    key: 'pluck_round_reset_days',
    label: 'Plucking: days allowed between two pluckings of the same round',
    group: 'Monitoring',
    type: 'number',
    unit: 'days',
    def: 2,
    min: 1,
    max: 120,
    dated: false,
    help: 'Pluckings of the same part of a field that are this many days apart or less belong to the same round. The next plucking more than this many days after the last one starts a NEW round, and a round not finished by then stays unfinished (the app card starts again from 0).'
  },
  {
    key: 'edit_window_days',
    label: 'Days a person may void their own entry',
    group: 'Data entry',
    type: 'number',
    unit: 'days',
    def: 3,
    min: 0,
    dated: false
  },
  {
    key: 'sync_grace_days',
    label: 'Days back an entry saved offline may still be uploaded',
    group: 'Data entry',
    type: 'number',
    unit: 'days',
    def: 3,
    min: 0,
    max: 14,
    dated: false,
    help: 'People can only enter data for today. An entry made offline today can still upload for this many days afterwards.'
  },
  {
    key: 'lock_before_date',
    label: 'Lock entries on or before this date',
    group: 'Data entry',
    type: 'date',
    def: '',
    dated: false,
    help: 'Nobody can add, edit or void records dated on or before this. Blank = no lock.'
  },
  {
    key: 'foliar_plan_tolerance_pct',
    label: 'Foliar: kg of a compound may differ from the plan by',
    group: 'Data entry',
    type: 'number',
    unit: '%',
    def: 10,
    min: 0,
    max: 100,
    dated: false,
    help: 'A spray event whose kg of a compound is further than this from the foliar plan (kg per ha x ha sprayed) is flagged for review, not blocked.'
  },
  {
    key: 'foliar_block_max_ha',
    label: 'Foliar calendar: most ha in one morning or evening block',
    group: 'Foliar schedule',
    type: 'number',
    unit: 'ha',
    def: 4.5,
    min: 0.5,
    max: 50,
    dated: false,
    help: 'The most a morning or an evening block may hold (the drone team sometimes sprays up to 4.5 ha in a block). A stamp can only be dropped into a block if the block then holds this many ha or less. The system aims at the ideal block below and uses this limit only when it must.'
  },
  {
    key: 'foliar_day_max_ha',
    label: 'Foliar calendar: most ha in one day',
    group: 'Foliar schedule',
    type: 'number',
    unit: 'ha',
    def: 9,
    min: 1,
    max: 100,
    dated: false,
    help: 'The most the drones can spray in a day (morning and evening together). Moves that would go above it are refused, and events above it are flagged.'
  },
  {
    key: 'foliar_morning_fill_ha',
    label: "Drone spray plan: ideal ha in a morning or evening block",
    group: 'Foliar schedule',
    type: 'number',
    unit: 'ha',
    def: 4,
    min: 0.5,
    max: 50,
    dated: false,
    help: "The system plans this many ha in the morning and this many in the evening (a division stays together in one block). Only when the day needs more than two such blocks are the blocks filled up to the block limit above. The drone team may still spray the evening ha in the morning and enter it that way."
  },
  {
    key: 'foliar_pluck_window_days',
    label: "Tomorrow's drone spray: plucked within the last days",
    group: 'Foliar schedule',
    type: 'number',
    unit: 'days',
    def: 2,
    min: 0,
    max: 14,
    dated: false,
    help: "A field (or the plucked part of it) can be sprayed when it was plucked today or in the days before: today, yesterday and this many days back (2 = today, yesterday and the day before)."
  },
  {
    key: 'drone_ha_per_hr_max',
    label: 'Drone ha/hour, highest plausible',
    group: 'Data entry',
    type: 'number',
    unit: 'ha/hr',
    def: '',
    min: 0,
    dated: false,
    help: 'Entries above this are flagged for review, not blocked. Blank = no check.'
  },
  {
    key: 'manual_ha_per_hr_max',
    label: 'Manual ha/hour, highest plausible',
    group: 'Data entry',
    type: 'number',
    unit: 'ha/hr',
    def: '',
    min: 0,
    dated: false
  },
  {
    key: 'leaf_kg_per_ha_max',
    label: 'Green leaf kg per plucked ha, highest plausible',
    group: 'Data entry',
    type: 'number',
    unit: 'kg/ha',
    def: '',
    min: 0,
    dated: false
  }
];

/** The TYPES of job role (2026-12-15). A role has a type; the type fixes the tasks, the field scope and the Home layout the person gets, so nothing depends on the role's NAME.
 *  Only the type 'custom' lets the Admin tick single tasks. `fields`: what a user of this type must be given under Users ('none', 'divisions' or 'fields'). `sees` is the plain-language list shown in Job roles and Users. */
const ROLE_TYPES = [
  {
    id: 'pilot',
    label: 'Drone pilot',
    summary: "Enters the day's drone spray sheet for the whole estate.",
    scope: 'drone',
    tasks: ['foliar.drone', 'foliar.release', 'foliar.calendar', 'monitor.daily'],
    fields: 'none',
    sees: ['Drone spray entry (the day sheet)', 'Drone spray plan (the foliar calendar, view only)', 'Today (plucking and spraying of the estate, no cost)', 'Pilot progress (the Dashboard)', 'Field breakdown (drone, manual, mixed)']
  },
  {
    id: 'sd',
    label: 'SD (division in charge)',
    summary: 'Plans on the foliar calendar and follows the results of the whole estate.',
    scope: 'all',
    tasks: ['foliar.schedule', 'foliar.tomorrow', 'foliar.release', 'monitor.daily'],
    fields: 'none',
    sees: ["Tomorrow's plan (the planning table for plucking, drone and manual spraying)", 'Foliar planning calendar (can move the stamps)', 'Today (plucking and spraying of the estate, no cost)', 'Experiment results (the Dashboard)', 'Field breakdown']
  },
  {
    id: 'fo',
    label: 'Field officer',
    summary: 'Enters the manual spraying of their own division(s).',
    scope: 'assigned',
    tasks: ['foliar.manual', 'foliar.calendar', 'division.home'],
    fields: 'divisions',
    sees: ['Manual spray entry (their division only)', 'Today (their division, no cost)', 'Field breakdown (their division)']
  },
  {
    id: 'afo',
    label: 'Assistant field officer',
    summary: 'Enters the plucking of their own fields. Sees nothing else.',
    scope: 'assigned',
    tasks: ['pluck.entry'],
    fields: 'fields',
    sees: ['Plucking entries for their own fields (their Home is this one screen)']
  },
  {
    id: 'viewer',
    label: 'Viewer',
    summary: 'Looks at the monitoring screens of the whole estate. Enters nothing.',
    scope: 'all',
    tasks: ['monitor.daily'],
    fields: 'none',
    sees: ['Dashboard', 'Today (no cost)']
  },
  {
    id: 'custom',
    label: 'Custom',
    summary: 'You choose the tasks and the fields yourself. Uses the classic menu of tabs.',
    scope: null,
    tasks: null,
    fields: 'depends',
    sees: []
  }
];
function roleTypeDef_(id) {
  return (
    ROLE_TYPES.filter(function (t) {
      return t.id === id;
    })[0] || null
  );
}
/** The type of a Roles row. A row saved before types existed has none: the seeded roles are recognised by name (once; setupApp then stores the type), every other role is custom. */
function roleTypeOf_(r) {
  if (r.is_admin) return 'admin';
  if (roleTypeDef_(String(r.role_type || ''))) return String(r.role_type);
  const byName = { 'assistant field officer': 'afo', 'field officer': 'fo', 'drone pilot': 'pilot', sd: 'sd', viewer: 'viewer' };
  return byName[String(r.role_name || '').trim().toLowerCase()] || 'custom';
}
/** The role as it applies: a typed role takes its tasks and field scope from its type (whatever the row still lists); a custom role keeps its own. */
function effectiveRole_(r) {
  if (!r || r.is_admin) return r;
  const t = roleTypeOf_(r),
    d = roleTypeDef_(t);
  if (!d || t === 'custom') return Object.assign({}, r, { role_type: 'custom' });
  return Object.assign({}, r, { role_type: t, tasks: d.tasks.join(','), field_scope: d.scope });
}

/** Roles created automatically at setup (the Admin can edit them, or add more). */
const SEED_ROLES = [
  {
    type: 'afo',
    name: 'Assistant Field Officer',
    description: 'Enters plucking for the fields assigned to them.',
    tasks: ['pluck.entry'],
    scope: 'assigned'
  },
  {
    type: 'fo',
    name: 'Field Officer',
    description:
      "Enters the manual foliar spraying of their division, sees the foliar calendar and the division home dashboard and supervises the AFOs, who enter the plucking. Drone spraying is entered by the pilot.",
    tasks: ['foliar.manual', 'foliar.calendar', 'division.home'],
    scope: 'assigned'
  },
  { type: 'pilot', name: 'Drone Pilot', description: "Enters the day's drone spray sheet for the whole estate; sees Today's plan and Tomorrow's plan, the day's results and the dashboard.", tasks: ['foliar.drone', 'foliar.calendar', 'monitor.daily'], scope: 'drone' },
  { type: 'sd', name: 'SD', description: 'Division in charge. Sees the foliar planning calendar and can edit it, the Daily results, the experiment Dashboard and the Field breakdown.', tasks: ['foliar.schedule', 'foliar.tomorrow', 'monitor.daily'], scope: 'all' },
  { type: 'viewer', name: 'Viewer', description: 'Sees the monitoring screens only.', tasks: ['monitor.daily'], scope: 'all' }
];

const LOGIN_MAX_FAILS = 5;
const LOGIN_LOCK_MINUTES = 15;
const SESSION_SECONDS = 21600; // 6 hours, the CacheService maximum
const PW_ITERATIONS = 500;

// ---- DataCheck.gs
/** DATA CHECK (owner only, read-only): is what the people entered stored correctly and consistently, and can the dashboard price it?
 *
 *  Run checkData() from the Apps Script editor as the script owner. It writes NOTHING. It reads each sheet once (checkContext_) and runs the checks of DATA_CHECKS one after the other; it reports, with a few examples of each:
 *    PROBLEMS  things that make a dashboard number wrong (a spray line whose event is missing or voided, an event whose fields do not add up to its hectares / kg / hours,
 *              a round that covers more than the field part, a plucking record on a method the field does not have, two plucking records for the same part on the same day,
 *              a sheet whose header row no longer matches the app, a number stored as text ...)
 *    WARNINGS  things that need a look but do not break the arithmetic (records on a day with no cost rate or price in force, entries flagged as implausible, spray lines with no event)
 *  The same function runs in the tests (tests/data-integrity.js) on the simulated year, and on deliberately damaged data to prove each check fires. */
function checkData() {
  requireOwner_();
  const r = checkData_(),
    t = formatDataCheck_(r);
  Logger.log(t);
  console.log(t);
  return t;
}

function formatDataCheck_(r) {
  const out = [
    'DATA CHECK  ' +
      (r.problems.length ? r.problems.length + ' kind(s) of PROBLEM' : 'no problems') +
      ', ' +
      r.warnings.length +
      ' kind(s) of warning'
  ];
  out.push(
    'Checked: ' +
      Object.keys(r.counts)
        .map(function (k) {
          return r.counts[k] + ' ' + k;
        })
        .join(', ')
  );
  r.problems.forEach(function (p) {
    out.push('PROBLEM  ' + p.n + ' x ' + p.cat + '  e.g. ' + p.ex.join(' | '));
  });
  r.warnings.forEach(function (p) {
    out.push('warning  ' + p.n + ' x ' + p.cat + '  e.g. ' + p.ex.join(' | '));
  });
  return out.join('\n');
}

/** What the checks collect: PROBLEMS (a dashboard number would be wrong) and WARNINGS (need a look), each kind with a count and the first few examples. */
function makeReporter_() {
  const P = {},
    W = {};
  const adder = function (map) {
    return function (cat, msg) {
      const x = map[cat] || (map[cat] = { cat: cat, n: 0, ex: [] });
      x.n++;
      if (x.ex.length < 4) x.ex.push(msg);
    };
  };
  const list = function (o) {
    return Object.keys(o).map(function (k) {
      return o[k];
    });
  };
  return {
    bad: adder(P),
    warn: adder(W),
    problems: function () {
      return list(P);
    },
    warnings: function () {
      return list(W);
    }
  };
}

/** Every sheet the checks need, read once, with the groupings several of them use. */
function checkContext_() {
  const today = todayStr_(),
    fieldBy = fieldIndex_(),
    events = dbAll_(SHEETS.SPRAY_EVENTS),
    lines = dbAll_(SHEETS.SPRAY),
    leaf = dbAll_(SHEETS.LEAF),
    fieldRows = dbAll_(SHEETS.FIELDS);
  const activeEv = {};
  events.forEach(function (e) {
    if (e.status === 'Active') activeEv[e.event_id] = e;
  });
  return {
    today: today,
    params: getParams_(today),
    fieldBy: fieldBy,
    fieldRows: fieldRows,
    events: events,
    lines: lines,
    leaf: leaf,
    activeEv: activeEv,
    activeLines: lines.filter(function (l) {
      return l.status === 'Active' && l.event_id && activeEv[l.event_id];
    }),
    activeLeaf: leaf.filter(function (r) {
      return r.status === 'Active';
    }),
    byEv: groupBy_(
      lines.filter(function (l) {
        return l.status === 'Active' && l.event_id;
      }),
      function (l) {
        return l.event_id;
      }
    ),
    counts: { fields: fieldRows.length, 'spray events': events.length, 'spray lines': lines.length, 'plucking records': leaf.length }
  };
}

const checkNear_ = function (a, b, tol) {
  return Math.abs(a - b) <= tol;
};
const checkFirstDate_ = function (list) {
  return list
    .map(function (x) {
      return x.date;
    })
    .sort()[0];
};

// ---- 1. every sheet has the header row the app expects (a moved or renamed column would make every number wrong)
function checkHeaders_(c, rep) {
  Object.keys(SCHEMA).forEach(function (name) {
    const cols = SCHEMA[name],
      head = sheet_(name).getRange(1, 1, 1, cols.length).getValues()[0];
    cols.forEach(function (col, i) {
      if (String(head[i]) !== col)
        rep.bad('sheet header differs from the app (' + name + ')', 'column ' + (i + 1) + ' is "' + head[i] + '", the app expects "' + col + '"');
    });
  });
}

// ---- 2. the fields (the raw rows: the app clamps a too-large drone area when it reads a field, so only the sheet itself shows it)
function checkFields_(c, rep) {
  c.fieldRows.forEach(function (f) {
    if (!asBool_(f.active)) return;
    if (!(f.area_ha > 0)) rep.bad('active field without an area', f.field_id);
    else if (Number(f.drone_ha) > f.area_ha + 0.0005)
      rep.bad('field drone area above the field area', f.field_id + ' ' + f.drone_ha + ' > ' + f.area_ha);
  });
}

// ---- 3. ids are unique
function checkUniqueIds_(c, rep) {
  const dup = function (list, key, what) {
    const seen = {};
    list.forEach(function (r) {
      if (seen[r[key]]) rep.bad('duplicate ' + what, r[key]);
      seen[r[key]] = true;
    });
  };
  dup(c.events, 'event_id', 'event id');
  dup(c.lines, 'record_id', 'spray record id');
  dup(c.leaf, 'record_id', 'plucking record id');
}

// ---- 4. spray events
function checkSprayEvents_(c, rep) {
  const bad = rep.bad,
    warn = rep.warn;
  c.events.forEach(function (e) {
    const tag = 'event ' + e.event_id + ' (' + e.date + ')';
    if (e.status !== 'Active' && e.status !== 'Voided') bad('spray event with an unknown status', tag + ' "' + e.status + '"');
    if (e.status !== 'Active') return;
    if (!isDate_(e.date)) return bad('spray event with an invalid date', tag);
    if (e.date > c.today) bad('spray event dated in the future', tag);
    if (METHODS.indexOf(e.method) < 0) bad('spray event without a method', tag);
    if (!(e.kg_applied > 0)) bad('spray event without kg', tag);
    const mx = mixOf_(e);
    if (mx) {
      const compounds = round_(
        mx.reduce(function (a, m) {
          return a + m.kg;
        }, 0),
        3
      );
      if (!checkNear_(compounds, Number(e.kg_applied), 0.002))
        bad('spray event whose four compounds do not add up to its kg', tag + ' ' + compounds + ' vs ' + e.kg_applied);
      if (FOURTH_COMPOUNDS.indexOf(e.fourth_name) < 0)
        bad('spray event with an unknown fourth compound (Urea or T65)', tag + ' "' + e.fourth_name + '"');
      if (
        mx.some(function (m) {
          return m.kg < 0;
        })
      )
        bad('spray event with a negative kg of a compound', tag);
    } else if (e.epsom_kg !== '' || e.wuxal_kg !== '' || e.fourth_kg !== '' || e.fourth_name !== '')
      bad('spray event with only some of its compound columns filled', tag);
    if (!(e.total_ha > 0)) bad('spray event without hectares', tag);
    if (!(e.men >= 1)) bad('spray event without men or drones', tag);
    if (e.method === 'Drone' && !isByManual_(e) && Number(e.drones) !== Number(e.men))
      bad('drone event whose drones and men differ (the app stores one man per drone)', tag + ' men ' + e.men + ' drones ' + e.drones);
    if ((e.method === 'Manual' || isByManual_(e)) && Number(e.drones) > 0) bad('manual event with drones', tag);
    if (isTime_(e.start_time) && isTime_(e.end_time)) {
      if (!checkNear_(Number(e.hours), (minutes_(e.end_time) - minutes_(e.start_time)) / 60, 0.002))
        bad('event hours differ from end - start', tag + ' ' + e.hours + ' h for ' + e.start_time + '-' + e.end_time);
    } else bad('spray event without a valid start and end time', tag);
    if (Number(e.hours) > 16) warn('spray event longer than 16 hours', tag + ' ' + e.hours + ' h');
    const odd = String(e.flags || '').split('; ').filter(function (x) { return x && x !== MANUAL_CREW_FLAG; }).join('; '); // (the mark of a drone part sprayed by the manual crew is not a warning)
    if (odd) warn('spray event flagged as implausible', tag + ' ' + odd);
  });
}

// ---- 5a. spray lines: each belongs to one active event and agrees with it
function checkSprayLines_(c, rep) {
  const bad = rep.bad,
    legacy = [];
  c.lines.forEach(function (l) {
    if (l.status !== 'Active') return;
    if (!l.event_id) {
      legacy.push(l);
      return;
    }
    const e = c.activeEv[l.event_id];
    if (!e) return bad('active spray line whose event is missing or voided', l.record_id + ' event ' + l.event_id);
    if (l.date !== e.date) bad('spray line on another date than its event', l.record_id);
    if (l.method !== e.method) bad('spray line of another method than its event', l.record_id);
    if (!c.fieldBy[l.field_id]) bad('spray line on an unknown field', l.record_id + ' ' + l.field_id);
    else if (partHa_(c.fieldBy[l.field_id], l.method) < MIN_LINE_HA)
      bad('spray line on a method the field does not have', l.record_id + ' ' + l.field_id + ' ' + l.method);
    if (!(l.area_ha > 0)) bad('spray line without hectares', l.record_id);
    if (Number(l.units) !== Number(e.men)) bad('spray line crew differs from its event', l.record_id + ' ' + l.units + ' vs ' + e.men);
    if (l.pct_total !== '' && (l.pct_total < 0 || l.pct_total > 100.0001))
      bad('spray line with a coverage outside 0-100%', l.record_id + ' ' + l.pct_total);
    if (!!mixOf_(l) !== !!mixOf_(e)) bad('spray line and its event differ in whether the four compounds were recorded', l.record_id);
    else if (mixOf_(e) && l.fourth_name !== e.fourth_name)
      bad('spray line with another fourth compound than its event', l.record_id + ' ' + l.fourth_name + ' vs ' + e.fourth_name);
  });
  if (legacy.length)
    rep.warn(
      'active spray lines with no event (older entries: the dashboard does not count them)',
      legacy.length + ' lines, first ' + legacy[0].record_id
    );
}

// ---- 5b. the lines of an event add up to the event
function checkEventTotals_(c, rep) {
  const bad = rep.bad;
  Object.keys(c.activeEv).forEach(function (id) {
    const e = c.activeEv[id],
      ls = c.byEv[id] || [],
      n = ls.length,
      tol = 0.0005 * n + 0.002;
    if (!n) return bad('active spray event without any field line', 'event ' + id + ' (' + e.date + ')');
    const sum = function (k) {
      return ls.reduce(function (a, l) {
        return a + (Number(l[k]) || 0);
      }, 0);
    };
    if (!checkNear_(sum('area_ha'), Number(e.total_ha), tol))
      bad('fields of an event do not add up to its hectares', id + ' lines ' + round_(sum('area_ha'), 3) + ' vs ' + e.total_ha);
    if (!checkNear_(sum('kg_applied'), Number(e.kg_applied), tol))
      bad('fields of an event do not add up to its kg', id + ' lines ' + round_(sum('kg_applied'), 3) + ' vs ' + e.kg_applied);
    if (!checkNear_(sum('hours'), Number(e.hours), tol))
      bad('fields of an event do not add up to its hours', id + ' lines ' + round_(sum('hours'), 3) + ' vs ' + e.hours);
    if (mixOf_(e))
      [
        ['zinc_kg', 'Zinc'],
        ['epsom_kg', 'Epsom salt'],
        ['wuxal_kg', 'Wuxal'],
        ['fourth_kg', 'the fourth compound']
      ].forEach(function (k) {
        if (!checkNear_(sum(k[0]), Number(e[k[0]]), tol))
          bad('fields of an event do not add up to its kg of ' + k[1], id + ' lines ' + round_(sum(k[0]), 3) + ' vs ' + e[k[0]]);
      });
  });
}

// ---- 6. rounds: no round covers more than the field part (spray and plucking)
function checkRounds_(c, rep) {
  const roundCheck = function (what, recs, resetDays) {
    const by = groupBy_(recs, function (r) {
      return r.field_id;
    });
    Object.keys(by).forEach(function (fid) {
      const f = c.fieldBy[fid];
      if (!f) return;
      partMethods_(f).forEach(function (m) {
        const ext = partExt_(f, m);
        if (!(ext > 0)) return;
        buildRounds_(partRecs_(f, m, by[fid]), ext, resetDays).forEach(function (rd) {
          if (rd.done_ha > ext + ROUND_TOL)
            rep.bad(
              what + ' round covering more than the field part',
              fieldLabel_(f) + ' ' + m + ' round from ' + rd.start + ': ' + rd.done_ha + ' ha of ' + ext
            );
        });
      });
    });
  };
  roundCheck('spray', c.activeLines, c.params.spray_round_reset_days);
  roundCheck('plucking', c.activeLeaf, c.params.pluck_round_reset_days);
}

// ---- 7. plucking records (and: no two for one part on one day)
function checkPluckingRecords_(c, rep) {
  const bad = rep.bad,
    seenLeaf = {};
  c.activeLeaf.forEach(function (r) {
    const tag = r.record_id + ' (' + r.date + ' ' + r.field_id + ')';
    if (!isDate_(r.date)) return bad('plucking record with an invalid date', tag);
    if (r.date > c.today) bad('plucking record dated in the future', tag);
    const f = c.fieldBy[r.field_id];
    if (!f) return bad('plucking record on an unknown field', tag);
    if (METHODS.indexOf(r.method) < 0) bad('plucking record without a method', tag);
    else if (partHa_(f, r.method) < MIN_LINE_HA) bad('plucking record on a method the field does not have', tag + ' ' + r.method);
    if (r.kg !== '' && r.kg !== undefined && Number(r.kg) < 0) bad('plucking record with a negative weight', tag);
    if (r.kg > 0 && !f.sample) rep.warn('plucking weight on a field that is not a yield sample field now', tag); // (a field that WAS the sample keeps its old weights)
    if (!(r.area_ha > 0)) bad('plucking record without hectares', tag);
    else if (METHODS.indexOf(r.method) >= 0 && r.area_ha > partHa_(f, r.method) + ROUND_TOL)
      bad('plucking record above the area of its field part', tag + ' ' + r.area_ha + ' ha of ' + partHa_(f, r.method));
    const key = r.date + '|' + r.field_id + '|' + r.method;
    if (seenLeaf[key]) bad('two active plucking records for one field part on one day', tag);
    seenLeaf[key] = true;
    if (r.flags) rep.warn('plucking record flagged as implausible', tag + ' ' + r.flags);
  });
}

// ---- 8. can the dashboard price it? (a record dated before the first rate gets cost 0 - see checkCostRates)
function checkPricing_(c, rep) {
  const rateAt = costRates_(true),
    act = costEvents_(
      Object.keys(c.activeEv).map(function (k) {
        return c.activeEv[k];
      })
    );
  const none = function (list, f, what) {
    const n = list.filter(function (x) {
      return isDate_(x.date) && !(f(rateAt(x.date)) > 0);
    });
    if (n.length) rep.warn(what, n.length + ' of ' + list.length + ', first ' + checkFirstDate_(n));
  };
  none(
    act.filter(function (e) {
      return e.method === 'Drone';
    }),
    function (r) {
      return r.drone_ha;
    },
    'drone events on a day with no drone charge in force (their labour counts as 0)'
  );
  none(
    act.filter(function (e) {
      return e.method === 'Manual';
    }),
    function (r) {
      return r.mp.cm_wage_day;
    },
    'manual events on a day with no daily wage in force (their labour counts as 0)'
  );
  none(
    act.filter(function (e) {
      return !mixOf_(e);
    }),
    function (r) {
      return r.compound.Zinc;
    },
    'older spray events (one total kg) on a day with no Zinc price in force (their foliar cost counts as 0)'
  );
  const noPrice = act.filter(function (e) {
    return mixOf_(e) && foliarUnpriced_(e, rateAt(e.date));
  });
  if (noPrice.length)
    rep.warn(
      'spray events with a compound that has no price in force on that day (that compound counts as 0 in the foliar cost)',
      noPrice.length + ' of ' + act.length + ', first ' + checkFirstDate_(noPrice)
    );
  const noPlan = act.filter(function (e) {
    return mixOf_(e) && !e.plan_id;
  });
  if (noPlan.length) rep.warn('spray events recorded when no foliar plan had been entered', noPlan.length + ', first ' + checkFirstDate_(noPlan));
  none(
    c.activeLeaf,
    function (r) {
      return r.gl;
    },
    'plucking records on a day with no made tea outturn or NSA in force (their revenue counts as 0)'
  );
}

// ---- 9. the foliar schedule (plan file template and the stamps of the months)
function checkSchedule_(c, rep) {
  const bad = rep.bad,
    warn = rep.warn,
    tplRows = templateAll_(),
    stm = dbAll_(SHEETS.STAMPS).filter(function (s) {
      return s.status === 'Active';
    });
  c.counts['plan blocks'] = tplRows.length;
  c.counts['calendar stamps'] = stm.length;
  tplRows.forEach(function (t) {
    if (!c.fieldBy[t.field_id]) bad('plan block of a field that does not exist', t.slot_id);
    else if (!(partHa_(c.fieldBy[t.field_id], 'Drone') > 0))
      warn('plan block of a field that has no drone area now', fieldLabel_(c.fieldBy[t.field_id]));
  });
  const perPart = {},
    perBlock = {},
    perDay = {};
  stm.forEach(function (s) {
    const f = c.fieldBy[s.field_id];
    if (!f) return bad('calendar stamp of a field that does not exist', s.stamp_id);
    if (!isDate_(s.date) || monthKey_(s.date) !== s.month)
      bad('calendar stamp whose date is not in its month', s.stamp_id + ' ' + s.date + ' / ' + s.month);
    if (HALVES.indexOf(s.half) < 0) bad('calendar stamp that is neither morning nor evening', s.stamp_id);
    if (!(s.ha > 0)) bad('calendar stamp without hectares', s.stamp_id);
    const k = s.month + '|' + s.field_id;
    perPart[k] = (perPart[k] || 0) + s.ha;
    perBlock[s.date + ' ' + s.half] = (perBlock[s.date + ' ' + s.half] || 0) + s.ha;
    perDay[s.date] = (perDay[s.date] || 0) + s.ha;
  });
  Object.keys(perPart).forEach(function (k) {
    const f = c.fieldBy[k.split('|')[1]];
    if (f && Math.abs(perPart[k] - partHa_(f, 'Drone')) > 0.006)
      warn(
        'the stamps of a field in a month do not add up to its drone area (the plan is out of date: load the plan file again)',
        fieldLabel_(f) + ' ' + k.split('|')[0] + ': stamps ' + round_(perPart[k], 2) + ' ha, drone area ' + partHa_(f, 'Drone') + ' ha'
      );
  });
  Object.keys(perBlock).forEach(function (k) {
    if (perBlock[k] > c.params.foliar_block_max_ha + 1e-9)
      warn('a morning or evening block holds more ha than the limit', k + ' ' + round_(perBlock[k], 2) + ' ha');
  });
  Object.keys(perDay).forEach(function (k) {
    if (perDay[k] > c.params.foliar_day_max_ha + 1e-9) warn('a day holds more ha than the limit', k + ' ' + round_(perDay[k], 2) + ' ha');
  });
}

/** The checks, in the order they are reported. Each is (context, reporter) and can be run alone on a damaged sheet. */
const DATA_CHECKS = [
  checkHeaders_,
  checkFields_,
  checkUniqueIds_,
  checkSprayEvents_,
  checkSprayLines_,
  checkEventTotals_,
  checkRounds_,
  checkPluckingRecords_,
  checkPricing_,
  checkSchedule_
];

function checkData_() {
  return withRequest_(function () {
    const rep = makeReporter_(),
      ctx = checkContext_();
    DATA_CHECKS.forEach(function (check) {
      check(ctx, rep);
    });
    return { problems: rep.problems(), warnings: rep.warnings(), counts: ctx.counts };
  });
}

/** For the OWNER, from the editor (read only): the manual spray events with the most men for their area, to find entries where the crew size or the area looks mistyped. Prints the shares and the 30 lowest ha-per-man events. */
function checkCrewRatio() {
  const ev = dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
    return e.status === 'Active' && e.method === 'Manual' && Number(e.men) > 0 && Number(e.total_ha) > 0;
  });
  const rows = ev
    .map(function (e) {
      return {
        date: e.date,
        men: Number(e.men),
        ha: Number(e.total_ha),
        hours: Number(e.hours) || 0,
        by: e.entered_by,
        id: e.event_id,
        per: Number(e.total_ha) / Number(e.men)
      };
    })
    .sort(function (a, b) {
      return a.per - b.per;
    });
  const n = rows.length,
    below = function (x) {
      return rows.filter(function (r) {
        return r.per < x;
      }).length;
    };
  console.log(
    'Manual events: ' +
      n +
      '; under 0.5 ha per man (the daily wage is paid in full, nobody earns overtime): ' +
      below(0.5) +
      '; under 0.25: ' +
      below(0.25) +
      '; under 0.1: ' +
      below(0.1) +
      '; under 0.05: ' +
      below(0.05)
  );
  console.log(
    rows
      .slice(0, 30)
      .map(function (r) {
        return r.date + ' men ' + r.men + ' ha ' + r.ha + ' (' + r.per.toFixed(3) + ' ha per man) ' + r.hours + ' h by ' + r.by;
      })
      .join('\n')
  );
}

/** For the OWNER, from the editor (read only): how many spray events carry the kg of each compound (priced compound by compound) and how many only one total kg (priced as Zinc). Prints the counts, per method and per month. */
function checkMaterial() {
  const ev = dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
    return e.status === 'Active';
  });
  const names = ['Zinc', 'Epsom salt', 'Wuxal', 'Urea', 'T65'];
  const tally = function (list) {
    const t = { n: list.length, oneTotal: 0, withMix: 0, all4: 0, kgOneTotal: 0, kgMix: 0 };
    names.forEach(function (x) {
      t[x] = 0;
    });
    list.forEach(function (e) {
      const mix = mixOf_(e);
      if (!mix) {
        t.oneTotal++;
        t.kgOneTotal += Number(e.kg_applied) || 0;
        return;
      }
      t.withMix++;
      let used = 0;
      mix.forEach(function (x) {
        t.kgMix += x.kg;
        if (x.kg > 0) {
          t[x.name]++;
          used++;
        }
      });
      if (used === 4) t.all4++;
    });
    return t;
  };
  const show = function (label, t) {
    return (
      label +
      ': ' +
      t.n +
      ' events; compound by compound ' +
      t.withMix +
      ' (zinc ' +
      t.Zinc +
      ', epsom ' +
      t['Epsom salt'] +
      ', wuxal ' +
      t.Wuxal +
      ', urea ' +
      t.Urea +
      ', t65 ' +
      t.T65 +
      ', all four ' +
      t.all4 +
      '); one total kg only (priced as zinc) ' +
      t.oneTotal +
      ' = ' +
      Math.round(t.kgOneTotal) +
      ' kg'
    );
  };
  const out = [show('ALL', tally(ev))];
  ['Drone', 'Manual'].forEach(function (m) {
    out.push(
      show(
        m,
        tally(
          ev.filter(function (e) {
            return e.method === m;
          })
        )
      )
    );
  });
  const months = {};
  ev.forEach(function (e) {
    const k = String(e.date).slice(0, 7);
    (months[k] = months[k] || []).push(e);
  });
  Object.keys(months)
    .sort()
    .forEach(function (k) {
      const t = tally(months[k]);
      out.push(k + ': ' + t.n + ' events, ' + t.withMix + ' by compound, ' + t.oneTotal + ' one total, all four ' + t.all4);
    });
  out.forEach(function (l) {
    console.log(l);
  });
}

/** OWNER ONLY. Deletes for good every VOIDED plucking record, spray line and spray event from the sheet (the Active rows stay). The audit log keeps its history and gets one DELETE_VOIDED line.
 *  Run it once the test entries are voided and you want them gone from the sheet. It cannot be undone. */
function deleteVoidedRecords() {
  requireOwner_();
  const out = [];
  [SHEETS.LEAF, SHEETS.SPRAY, SHEETS.SPRAY_EVENTS].forEach(function (name) {
    const all = dbAll_(name),
      keep = all.filter(function (r) {
        return r.status !== 'Voided';
      });
    if (keep.length === all.length) {
      out.push(name + ': no voided rows, kept ' + keep.length);
      return;
    }
    clearRows_(name);
    for (let i = 0; i < keep.length; i += 500) dbAppend_(name, keep.slice(i, i + 500));
    out.push(name + ': deleted ' + (all.length - keep.length) + ', kept ' + keep.length);
  });
  bumpEpoch_();
  audit_('owner', 'DELETE_VOIDED', 'records', '', out.join('; '));
  const t = 'VOIDED ROWS DELETED. ' + out.join('. ');
  Logger.log(t);
  console.log(t);
  return t;
}

/** OWNER ONLY, read-only. The estate in numbers for the methodology document: fields by type, areas, and how many mixed fields have both parts at or above 0.5, 1 and 1.5 ha. */
function estateFacts() {
  requireOwner_();
  const idx = fieldIndex_(),
    fl = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .filter(function (f) {
        return f.active;
      });
  const T = {
      Manual: { n: 0, ha: 0, d: 0, m: 0 },
      Drone: { n: 0, ha: 0, d: 0, m: 0 },
      Mixed: { n: 0, ha: 0, d: 0, m: 0 }
    },
    P = { 0.5: [0, 0, 0], 1: [0, 0, 0], 1.5: [0, 0, 0] },
    D = {};
  fl.forEach(function (f) {
    const a = Number(f.area_ha) || 0,
      d = Number(f.drone_ha) || 0,
      m = a - d,
      k = d <= 0 ? 'Manual' : m <= 0.0005 ? 'Drone' : 'Mixed';
    T[k].n++;
    T[k].ha += a;
    T[k].d += d;
    T[k].m += m;
    D[f.division] = D[f.division] || { n: 0, ha: 0 };
    D[f.division].n++;
    D[f.division].ha += a;
    if (k === 'Mixed')
      Object.keys(P).forEach(function (t) {
        if (d >= Number(t) - 1e-9 && m >= Number(t) - 1e-9) {
          P[t][0]++;
          P[t][1] += d;
          P[t][2] += m;
        }
      });
  });
  const r = function (v) {
    return Math.round(v * 100) / 100;
  };
  const out = [
    'ESTATE FACTS. Active fields: ' +
      fl.length +
      ', total ' +
      r(
        fl.reduce(function (t, f) {
          return t + (Number(f.area_ha) || 0);
        }, 0)
      ) +
      ' ha'
  ];
  Object.keys(T).forEach(function (k) {
    out.push(k + ': ' + T[k].n + ' fields, ' + r(T[k].ha) + ' ha (drone part ' + r(T[k].d) + ', manual part ' + r(T[k].m) + ')');
  });
  Object.keys(P).forEach(function (t) {
    out.push('Pairs with both parts >= ' + t + ' ha: ' + P[t][0] + ' (drone part ' + r(P[t][1]) + ' ha, manual part ' + r(P[t][2]) + ' ha)');
  });
  Object.keys(D).forEach(function (k) {
    out.push('Division ' + k + ': ' + D[k].n + ' fields, ' + r(D[k].ha) + ' ha');
  });
  out.forEach(function (l) {
    console.log(l);
  });
  return out.join(String.fromCharCode(10));
}

// ---- DayCosts.gs
/** The DAILY COST MODEL: what one day of foliar spraying cost, in three scenarios, and how many workers and how much green leaf it freed.
 *
 *  For a day the app knows the hectares sprayed by drone and by hand, and the men of the manual crews. From them:
 *   - MEN PER HECTARE (manual) = that day's manual men / that day's manual hectares. When nobody sprayed by hand that day, the NORM is used (0.5 ha per person = 2 men per ha).
 *   - The workers a given area would need by hand = hectares x men per hectare.
 *   - Green leaf capacity = workers x the leaf norm of one worker (kg per day) (a capacity: it becomes leaf only when those people really pluck).
 *
 *  THREE SCENARIOS, each with its cost parts, its workers and its leaf:
 *    actual      = what really happened that day (the drone area by drone, the manual area by hand);
 *    all_manual  = the whole area sprayed by hand (workers = total ha x men per ha);
 *    all_drone   = the whole area sprayed by drone.
 *
 *  MANUAL PAY (Elpitiya norm): a person who covers the norm area (0.5 ha: two people per hectare) gets the daily wage whatever the hours, a person who covers less is paid in proportion (0.3 ha = 0.3 / 0.5 of the wage); every hectare beyond the norm pays
 *  the overtime rate (the pay of one extra block / the block size, pro rata). A crew of n people on h ha: each covers h / n; pay = n x (wage x min(1, (h/n) / norm) + max(0, h/n - norm) x extra rate per ha).
 *  DRONE DAY: charge per ha x ha + EPP workers x their daily wage + fuel (distance / km per litre x price per litre). The workers and the distance belong to the DAY (one vehicle trip, one
 *  helper), not to each event; the distance and helpers come from the drone events themselves (the field officer reports them); an event that says nothing (an older one) uses the usual values (marked as an estimate).
 *  Every cost part says whether EPP supplies it (the helper's wage, the fuel), so a screen can show "what if CAFT supplied it".
 *  The foliar compounds are a separate MATERIAL part (kg of each compound x its price that day), the same per hectare whichever way the area is sprayed unless the day shows otherwise.
 */

const SCENARIO_LABELS = {
  actual: 'What actually happened',
  all_manual: 'If all of it was sprayed by hand',
  all_drone: 'If all of it was sprayed by drone'
};

/** What a worker is paid for each hectare beyond the norm: the pay of one overtime block / the size of the block (1,500 per 0.5 ha = 3,000 per ha). */
function extraRatePerHa_(p) {
  return p.cm_extra_block_ha > 0 ? p.cm_extra_block_pay / p.cm_extra_block_ha : 0;
}

/** The pay of a manual crew of `persons` people on `ha` hectares (persons may be a fraction when it is only a "how many would be needed" figure). */
function manualPay_(persons, ha, p) {
  if (!(persons > 0) || !(ha > 0)) return { wages: 0, extra: 0, total: 0 };
  const each = ha / persons,
    extraHa = Math.max(0, each - p.cm_norm_ha);
  // a worker who covers less than the norm is paid in proportion: the wage x (area covered / norm area)
  const wages = p.cm_norm_ha > 0 ? persons * p.cm_wage_day * Math.min(1, each / p.cm_norm_ha) : persons * p.cm_wage_day,
    extra = persons * extraHa * extraRatePerHa_(p); // overtime is paid pro rata: the block pay per block size, for every ha beyond the norm
  return { wages: wages, extra: extra, total: wages + extra };
}

/** The workings of one crew's pay, to show on the screen: `persons` people share `ha` equally; each gets the wage and, for every hectare beyond the norm, the overtime rate. Null when there is no crew. */
function workings_(persons, ha, p) {
  if (!(persons > 0) || !(ha > 0)) return null;
  const each = ha / persons,
    extraHa = Math.max(0, each - p.cm_norm_ha),
    rate = extraRatePerHa_(p),
    wageEach = p.cm_norm_ha > 0 ? p.cm_wage_day * Math.min(1, each / p.cm_norm_ha) : p.cm_wage_day,
    payEach = wageEach + extraHa * rate;
  return {
    persons: round_(persons, 2),
    ha: round_(ha, 3),
    ha_each: round_(each, 3),
    norm_ha: p.cm_norm_ha,
    wage: p.cm_wage_day,
    wage_each: round_(wageEach, 2),
    extra_ha_each: round_(extraHa, 3),
    extra_rate_per_ha: round_(rate, 2),
    pay_each: round_(payEach, 2),
    total: round_(persons * payEach, 2)
  };
}

/** The cost-model rates are dated (effective from a day). A day BEFORE the first value of a rate used to get the default (0), so its pay silently lost the overtime or the wage. Now such a day uses the
 *  rate's first value, and `notes` says so (the screen shows it as a warning). */
const COST_RATE_KEYS = [
  'cm_wage_day',
  'cm_norm_ha',
  'cm_extra_block_ha',
  'cm_extra_block_pay',
  'drone_rate_per_ha',
  'cd_helper_wage',
  'cd_km_per_l',
  'cd_fuel_price',
  'cd_workers',
  'cd_default_km',
  'lf_kg_per_worker'
];
/** The entry of a dated parameter that stands nearest to a day on which none is in force: the first one that starts after the day, else the latest one. */
function nearestParamRow_(mine, date) {
  const after = mine
    .filter(function (r) {
      return r.effective_from > date;
    })
    .sort(function (x, y) {
      return x.effective_from < y.effective_from ? -1 : 1;
    });
  let near = after[0];
  if (!near) {
    near = mine[0];
    mine.forEach(function (r) {
      if ((r.effective_to || r.effective_from) >= (near.effective_to || near.effective_from)) near = r;
    });
  }
  return near;
}
function costParams_(date, notes) {
  const p = getParams_(date),
    rows = dbAll_(SHEETS.PARAMS);
  COST_RATE_KEYS.forEach(function (key) {
    const def = paramDef_(key);
    if (!def || !def.dated) return;
    const mine = rows.filter(function (r) {
      return r.key === key;
    });
    if (!mine.length || paramPick_(mine, date)) return;
    // no entry is in force that day (before the first one, or in a gap between two): the nearest entry is used, and the screen says so
    const after = mine.filter(function (r) {
      return r.effective_from > date;
    });
    const near = nearestParamRow_(mine, date);
    p[key] = parseParam_(def, near.value);
    notes.push(
      after.length &&
        mine.every(function (r) {
          return r.effective_from > date;
        })
        ? '"' + def.label + '" starts on ' + near.effective_from + '; the days before it use that first value (Parameters, ' + def.group + ').'
        : '"' + def.label + '" has no entry for ' + date + '; the nearest entry (' + near.value + ') is used (Parameters, ' + def.group + ').'
    );
  });
  return p;
}

/** The manual men and hectares of every day that has manual spraying: {date: {men, ha}}. */
function manualDays_(events) {
  const out = {};
  events.forEach(function (e) {
    if (e.method !== 'Manual') return;
    const d = out[e.date] || (out[e.date] = { men: 0, ha: 0, mh: 0 });
    d.men += Number(e.men) || 0;
    d.ha += Number(e.total_ha) || 0;
    d.mh += (Number(e.men) || 0) * (Number(e.hours) || 0); // man hours: the men of the crew x the hours it worked
  });
  return out;
}

/** The drone days: {date: {ha, hours, hh}} with the drone area, the hours the drones worked (the events added up) and the helper hours (each event's helpers x its hours). */
function droneDays_(events) {
  const out = {};
  events.forEach(function (e) {
    if (e.method !== 'Drone') return;
    const hrs = Number(e.hours) || 0,
      d = out[e.date] || (out[e.date] = { ha: 0, hours: 0, hh: 0 });
    d.ha += Number(e.total_ha) || 0;
    d.hours += hrs;
    d.hh += (Number(e.helpers) || 0) * hrs;
  });
  return out;
}

/** A rate per hectare for a day: its own value when that day has the area and the figure, else the latest EARLIER day that has both. `key` is the figure of the day (mh, hours). Null when no day has it. */
function ratePerHaOf_(date, days, key) {
  const own = days[date];
  if (own && own.ha > 0 && own[key] > 0) return own[key] / own.ha;
  let best = '';
  Object.keys(days).forEach(function (d) {
    if (d < date && days[d].ha > 0 && days[d][key] > 0 && d > best) best = d;
  });
  return best ? days[best][key] / days[best].ha : null;
}

/** Men per hectare to use for a day: its own manual spraying (the men and the area of that day), else the NORM (the area one person must cover for the daily wage: 0.5 ha = 2 men per ha).
 *  {value, source: 'today' | 'norm', from} or null when there is no norm either. (Until 2026-12-06 a day with no manual spraying borrowed the latest earlier manual day's men per ha; the user wants the norm.) */
function menPerHa_(date, mdays, p) {
  const own = mdays[date];
  if (own && own.ha > 0 && own.men > 0) return { value: own.men / own.ha, source: 'today', from: date };
  return p && p.cm_norm_ha > 0 ? { value: 1 / p.cm_norm_ha, source: 'norm', from: '' } : null;
}

/** Hours one man works on a manual day: the day's own (man hours / men), else the latest earlier day that has both. Null when none. */
function hoursPerManOf_(date, mdays) {
  const own = mdays[date];
  if (own && own.men > 0 && own.mh > 0) return own.mh / own.men;
  let best = '';
  Object.keys(mdays).forEach(function (d) {
    if (d < date && mdays[d].men > 0 && mdays[d].mh > 0 && d > best) best = d;
  });
  return best ? mdays[best].mh / mdays[best].men : null;
}

/** The drone day record of a date (workers, km) or the defaults. */
function droneDayOf_(date, p) {
  const row = dbAll_(SHEETS.DRONE_DAYS).filter(function (r) {
    return r.date === date && r.status === 'Active';
  })[0];
  const km = row && row.km !== '' ? Number(row.km) : null,
    workers = row && row.workers !== '' ? Number(row.workers) : null;
  const useKm = km === null ? p.cd_default_km : km,
    useWorkers = workers === null ? p.cd_workers : workers;
  return {
    km: useKm,
    km_estimated: km === null,
    workers: useWorkers,
    workers_estimated: workers === null,
    litres: p.cd_km_per_l > 0 ? useKm / p.cd_km_per_l : 0,
    entered_by: row ? row.entered_by : '',
    note: row ? row.note : ''
  };
}

/** The drone day from the day's drone events. A drone event reported by the field officer says how many EPP helpers went with the drone and how many km our vehicle drove: those
 *  are added up over the day's drone events (one vehicle and one helper team per division). An older drone event says nothing: the old Drone days record of that date (no longer editable; the screen was removed) or the usual values
 *  then stands for those events, once. `dd` is the office / usual value of the day. */
function droneDayFromEvents_(dayEvents, dd) {
  const f = droneDayFigures_(dayEvents); // the Drone sheet's figures count once for the day, older division events add
  const km = f.km,
    helpers = f.helpers,
    kmAny = f.kmTold,
    helpAny = f.helpersTold,
    kmMissing = f.kmMissing,
    helpMissing = f.helpersMissing;
  if (!kmAny && !helpAny) return dd; // nothing was reported with the events
  const useKm = km + (kmMissing ? dd.km : 0),
    useHelpers = helpers + (helpMissing ? dd.workers : 0);
  return Object.assign({}, dd, {
    km: useKm,
    km_estimated: kmMissing && dd.km_estimated,
    workers: useHelpers,
    workers_estimated: helpMissing && dd.workers_estimated,
    from_events: true
  });
}

/** A scenario from the area sprayed by hand (manual: {persons, ha, pay}: the pay worked out crew by crew, or from the whole group when not given) and by drone (ha), with the day's drone-day facts and the material cost. */
function scenario_(key, manual, droneHa, dd, p, charge, material, hrs) {
  hrs = hrs || { manual: null, helper: null };
  const parts = [];
  const crews = manual.crews || (manual.ha > 0 ? [workings_(manual.persons, manual.ha, p)] : []);
  const pay = manual.pay || manualPay_(manual.persons, manual.ha, p);
  const add = function (k, label, method, amount, epp) {
    parts.push({ key: k, label: label, method: method, amount: round_(amount, 2), epp: !!epp });
  };
  if (manual.ha > 0) {
    add('manual_wages', 'Daily wages of the spray crew', 'Manual', pay.wages, true);
    add('manual_extra', 'Extra pay for hectares beyond the norm', 'Manual', pay.extra, true);
  }
  const droneDay = droneHa > 0;
  if (droneDay) {
    add('drone_charge', 'Drone charge (per hectare)', 'Drone', droneHa * charge, false);
    add('drone_helper', 'EPP helper with the drone (daily wage)', 'Drone', dd.workers * p.cd_helper_wage, true);
    add('drone_fuel', 'Fuel for the vehicle', 'Drone', dd.litres * p.cd_fuel_price, true);
  }
  add('material', 'Foliar compounds (material)', '', material, false);
  const operating = parts
    .filter(function (x) {
      return x.key !== 'material';
    })
    .reduce(function (t, x) {
      return t + x.amount;
    }, 0);
  const total = operating + round_(material, 2);
  const ha = manual.ha + droneHa;
  const sum = function (method) {
    return parts
      .filter(function (x) {
        return x.method === method;
      })
      .reduce(function (t, x) {
        return t + x.amount;
      }, 0);
  };
  return {
    key: key,
    label: SCENARIO_LABELS[key],
    manual_ha: round_(manual.ha, 3),
    drone_ha: round_(droneHa, 3),
    ha: round_(ha, 3),
    parts: parts,
    operating_cost: round_(operating, 2),
    cost: round_(total, 2),
    per_ha: ha > 0 ? round_(total / ha, 2) : 0,
    operating_per_ha: ha > 0 ? round_(operating / ha, 2) : 0,
    manual: { ha: round_(manual.ha, 3), cost: round_(sum('Manual'), 2), per_ha: manual.ha > 0 ? round_(sum('Manual') / manual.ha, 2) : 0 },
    drone: { ha: round_(droneHa, 3), cost: round_(sum('Drone'), 2), per_ha: droneHa > 0 ? round_(sum('Drone') / droneHa, 2) : 0 },
    crews: crews.filter(Boolean),
    manual_hours: hrs.manual === null ? null : round_(hrs.manual, 2),
    helper_hours: hrs.helper === null ? null : round_(hrs.helper, 2),
    man_hours: hrs.manual === null || hrs.helper === null ? null : round_(hrs.manual + hrs.helper, 2),
    persons: round_(manual.persons, 2),
    helpers: droneDay ? dd.workers : 0,
    persons_total: round_(manual.persons + (droneDay ? dd.workers : 0), 2)
  };
}

/** The three scenarios of one day. */
function dayCosts_(date, events, mdays) {
  const notes = [],
    p = costParams_(date, notes),
    rates = costRates_()(date);
  const day = events.filter(function (e) {
    return e.date === date;
  });
  let droneHa = 0,
    manHa = 0,
    manMen = 0,
    matDrone = 0,
    matManual = 0,
    droneEv = 0,
    sheetDay = false,
    manEv = 0;
  day.forEach(function (e) {
    const ha = Number(e.total_ha) || 0,
      mat = foliarCost_(e, rates);
    if (e.method === 'Drone') {
      droneHa += ha;
      matDrone += mat;
      if (!e.block) droneEv++; // an entry of the Drone sheet is ONE entry for the day, however many blocks it has (counted once below)
      else sheetDay = true;
    } else if (e.method === 'Manual') {
      manHa += ha;
      manMen += Number(e.men) || 0;
      matManual += mat;
      manEv++;
    }
  });
  if (sheetDay) droneEv++;
  const totalHa = droneHa + manHa,
    ref = menPerHa_(date, mdays, p),
    ddBase = droneDayOf_(date, p),
    dd = droneDayFromEvents_(day, ddBase);
  dd.litres = p.cd_km_per_l > 0 ? dd.km / p.cd_km_per_l : 0;
  // the rates this day used, so the screen can show how the helper pay and the fuel were worked out (a rate that is 0 on this day is then plain to see)
  dd.helper_wage = p.cd_helper_wage;
  dd.km_per_l = p.cd_km_per_l;
  dd.fuel_price = p.cd_fuel_price;
  // the manual pay of what really happened: crew by crew (each manual event is one crew's work of the day)
  const actualManual = { persons: 0, ha: 0, crews: [], pay: { wages: 0, extra: 0, total: 0 } };
  day.forEach(function (e) {
    if (e.method !== 'Manual') return;
    const men = Number(e.men) || 0,
      ha = Number(e.total_ha) || 0,
      pay = manualPay_(men, ha, p);
    actualManual.persons += men;
    actualManual.crews.push(workings_(men, ha, p));
    actualManual.ha += ha;
    actualManual.pay.wages += pay.wages;
    actualManual.pay.extra += pay.extra;
    actualManual.pay.total += pay.total;
  });
  // man hours: the men of every manual crew x its hours, and the drone helpers x the hours of the drone events (an event that did not say how many helpers went counts the usual number)
  let manualHours = 0,
    helperHours = 0,
    missHrs = 0;
  day.forEach(function (e) {
    const hrs = Number(e.hours) || 0;
    if (e.method === 'Manual') manualHours += (Number(e.men) || 0) * hrs;
    else if (e.method === 'Drone') {
      if (e.helpers !== '' && e.helpers !== null && e.helpers !== undefined && isFinite(Number(e.helpers))) helperHours += Number(e.helpers) * hrs;
      else missHrs = Math.max(missHrs, hrs);
    }
  });
  helperHours += ddBase.workers * missHrs;
  const hoursPerMan = hoursPerManOf_(date, mdays),
    refDroneH = ratePerHaOf_(date, droneDays_(events), 'hours');
  const matPerHa = totalHa > 0 ? (matDrone + matManual) / totalHa : 0;
  const matOf = function (method) {
    if (method === 'Drone' && droneHa > 0) return matDrone / droneHa;
    if (method === 'Manual' && manHa > 0) return matManual / manHa;
    return matPerHa;
  };
  const warnings = notes.slice();
  (rates.notes || []).forEach(function (w) {
    if (warnings.indexOf(w) < 0) warnings.push(w);
  });
  // a drone entry that says 0 helpers or 0 km is believed (the officer knows), but the page says what that does to the cost
  const zero = function (field) {
    return day.some(function (e) {
      return e.method === 'Drone' && e.date === date && e[field] !== '' && e[field] !== null && e[field] !== undefined && Number(e[field]) === 0;
    });
  };
  if (zero('helpers'))
    warnings.push('A drone entry of ' + date + ' says 0 EPP helpers went, so no helper pay is counted for it. Change the entry if a helper did go.');
  if (zero('km'))
    warnings.push('A drone entry of ' + date + ' says 0 km driven, so no fuel is counted for it. Change the entry if the vehicle did drive.');
  const need = function (key, label, effect) {
    if (!(p[key] > 0)) warnings.push(label + ' is not set (Parameters, ' + paramDef_(key).group + ')' + (effect ? ': ' + effect : ''));
  };
  need('cm_wage_day', 'The daily wage');
  need(
    'cm_extra_block_pay',
    'The overtime pay for each extra block',
    'until it is set, no extra pay is counted for the hectares beyond the norm, so the manual cost is too low'
  );
  need('cm_extra_block_ha', 'The size of one overtime block', 'no extra pay is counted for the hectares beyond the norm');
  if (droneHa > 0 || totalHa > 0) need('drone_rate_per_ha', 'The drone charge per hectare');
  if (droneHa > 0) {
    need('cd_helper_wage', 'The drone helper wage');
    need('cd_km_per_l', 'The fuel consumption');
    need('cd_fuel_price', 'The fuel price');
  }
  const out = { date: date, facts: {}, scenarios: [], warnings: warnings };
  const actual = scenario_('actual', actualManual, droneHa, dd, p, p.drone_rate_per_ha, matDrone + matManual, {
    manual: manualHours,
    helper: helperHours
  });
  out.scenarios.push(actual);
  // all by hand: how many workers the whole area would need
  const menNeeded = ref ? totalHa * ref.value : null;
  if (menNeeded !== null && totalHa > 0) {
    out.scenarios.push(
      scenario_('all_manual', { persons: menNeeded, ha: totalHa }, 0, dd, p, p.drone_rate_per_ha, totalHa * matOf('Manual'), {
        manual: hoursPerMan === null ? null : menNeeded * hoursPerMan,
        helper: 0
      })
    );
  } else
    out.scenarios.push({
      key: 'all_manual',
      label: SCENARIO_LABELS.all_manual,
      unavailable:
        totalHa > 0
          ? 'The norm (the area one person must cover for the daily wage) is not set, so the men per hectare are not known.'
          : 'No spraying this day.'
    });
  // all by drone
  out.scenarios.push(
    totalHa > 0
      ? scenario_('all_drone', { persons: 0, ha: 0 }, totalHa, dd, p, p.drone_rate_per_ha, totalHa * matOf('Drone'), {
          manual: 0,
          helper: refDroneH === null ? null : dd.workers * refDroneH * totalHa
        })
      : { key: 'all_drone', label: SCENARIO_LABELS.all_drone, unavailable: 'No spraying this day.' }
  );
  // workers saved and green leaf, against the all-manual baseline and against what happened
  const base = out.scenarios[1].unavailable ? null : out.scenarios[1].persons_total,
    act = actual.persons_total,
    baseH = out.scenarios[1].unavailable ? null : out.scenarios[1].man_hours,
    actH = actual.man_hours;
  out.scenarios.forEach(function (s) {
    if (s.unavailable) return;
    s.saved_persons = base === null ? null : round_(base - s.persons_total, 2);
    s.saved_hours = baseH === null || s.man_hours === null ? null : round_(baseH - s.man_hours, 2);
    s.hours_vs_actual = actH === null || s.man_hours === null ? null : round_(actH - s.man_hours, 2);
    s.leaf_added_kg = base === null ? null : round_((base - s.persons_total) * p.lf_kg_per_worker, 1);
    s.leaf_vs_actual_kg = round_((act - s.persons_total) * p.lf_kg_per_worker, 1);
  });
  out.facts = {
    drone_ha: round_(droneHa, 3),
    manual_ha: round_(manHa, 3),
    total_ha: round_(totalHa, 3),
    drone_events: droneEv,
    manual_events: manEv,
    manual_men: manMen,
    men_per_ha: ref ? round_(ref.value, 3) : null,
    men_per_ha_source: ref ? ref.source : '',
    men_per_ha_from: ref ? ref.from : '',
    men_needed_by_hand: menNeeded === null ? null : round_(menNeeded, 2),
    drone_area_men_needed: ref ? round_(droneHa * ref.value, 2) : null, // the workers the drone area alone would have needed by hand
    drone_area_leaf_kg: ref ? round_(droneHa * ref.value * p.lf_kg_per_worker, 1) : null, // and the green leaf those workers could pluck (gross: the EPP helper of the drone is not taken off)
    leaf_kg_per_worker: p.lf_kg_per_worker,
    material_drone: round_(matDrone, 2),
    material_manual: round_(matManual, 2)
  };
  out.drone_day = droneHa > 0 ? dd : null;
  return out;
}
/** Daily comparison screen: the three scenarios of one day. */
function api_dayCosts(token, date) {
  return wrap_(function () {
    authz_(token, ['monitor.daily']);
    const d = String(date || todayStr_());
    if (!isDate_(d)) fail_('Choose a date.', 'VALIDATION');
    const events = costEvents_(
      dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
        return e.status === 'Active' && isDate_(e.date);
      })
    ); // (a drone part sprayed by the manual crew is costed as manual)
    return dayCosts_(d, events, manualDays_(events));
  });
}

/** The period of the Operation details screen: one day, the week (Monday to Sunday) or the calendar month that holds `date`, never past today. {from, to, label_mode}. */
function opPeriod_(mode, date, today) {
  let from = date,
    to = date;
  if (mode === 'week') {
    const dow = (new Date(date + 'T00:00:00Z').getUTCDay() + 6) % 7; // Monday = 0
    from = addDays_(date, -dow);
    to = addDays_(from, 6);
  } else if (mode === 'month') {
    from = date.slice(0, 7) + '-01';
    const next = new Date(Date.UTC(Number(date.slice(0, 4)), Number(date.slice(5, 7)), 1)); // first day of the next month
    to = addDays_(next.toISOString().slice(0, 10), -1);
  }
  return { from: from, to: to > today ? today : to };
}

/** Add the amounts of cost parts that share a key: parts is a list of lists of {key, label, method, amount, epp}. */
function sumParts_(lists) {
  const order = [],
    byKey = {};
  lists.forEach(function (list) {
    list.forEach(function (x) {
      if (!byKey[x.key]) {
        byKey[x.key] = { key: x.key, label: x.label, method: x.method, amount: 0, epp: x.epp };
        order.push(x.key);
      }
      byKey[x.key].amount += x.amount;
    });
  });
  return order.map(function (k) {
    byKey[k].amount = round_(byKey[k].amount, 2);
    return byKey[k];
  });
}

/** Operation details screen: what happened over a day, a week or a month (the method cards: fields, area, cost, cost per ha) and the same area in the three scenarios (what actually happened,
 *  all by hand, all by drone), added up day by day (a day's men per ha, wages and drone day are its own). A day with no manual spraying recorded yet cannot say how many workers all-by-hand would
 *  need, so it is left out of the three scenarios (and counted in days_not_compared); the method cards always cover every day. q = {mode: 'day' | 'week' | 'month', date}. */
function api_opDetails(token, q) {
  return wrap_(function () {
    authz_(token, ['monitor.daily']);
    q = q || {};
    const mode = ['day', 'week', 'month'].indexOf(q.mode) >= 0 ? q.mode : 'day',
      today = todayStr_(),
      date = String(q.date || today);
    if (!isDate_(date)) fail_('Choose a date.', 'VALIDATION');
    const per = opPeriod_(mode, date > today ? today : date, today);
    const events = costEvents_(
      dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
        return e.status === 'Active' && isDate_(e.date);
      })
    );
    let dayWork = null;
    const mdays = manualDays_(events),
      rateAt = costRates_(),
      inRange = events.filter(function (e) {
        return e.date >= per.from && e.date <= per.to;
      });
    const dates = [];
    inRange.forEach(function (e) {
      if (dates.indexOf(e.date) < 0) dates.push(e.date);
    });
    dates.sort();
    // the fields sprayed, with the area each one was covered by each method
    const methodOf = {};
    inRange.forEach(function (e) {
      methodOf[e.event_id] = e.method;
    });
    const idx = fieldIndex_(),
      fieldRows = { Manual: {}, Drone: {} };
    dbAll_(SHEETS.SPRAY).forEach(function (l) {
      const m = methodOf[l.event_id];
      if (l.status !== 'Active' || !m || !(Number(l.area_ha) > 0)) return;
      const f = idx[l.field_id],
        row =
          fieldRows[m][l.field_id] || (fieldRows[m][l.field_id] = { field_id: l.field_id, label: f ? fieldLabel_(f) : l.field_id, ha: 0, days: {} });
      row.ha += Number(l.area_ha);
      row.days[l.date] = true;
    });
    const fieldList = function (m) {
      return Object.keys(fieldRows[m])
        .map(function (k) {
          const r = fieldRows[m][k];
          return { field_id: r.field_id, label: r.label, ha: round_(r.ha, 3), days: Object.keys(r.days).length };
        })
        .sort(function (a, b) {
          return a.label < b.label ? -1 : a.label > b.label ? 1 : 0;
        });
    };
    // day by day
    const warnings = [],
      scen = { actual: [], all_manual: [], all_drone: [] };
    const tot = {
      Manual: { ha: 0, events: 0, men: 0, hours: 0, material: 0, parts: [] },
      Drone: { ha: 0, events: 0, helpers: 0, hours: 0, km: 0, estimated: false, material: 0, parts: [] }
    };
    let compared = 0,
      norm = 0;
    dates.forEach(function (d) {
      const dc = dayCosts_(d, events, mdays),
        actual = dc.scenarios[0];
      dc.warnings.forEach(function (w) {
        if (warnings.indexOf(w) < 0) warnings.push(w);
      });
      norm = dc.facts.leaf_kg_per_worker;
      if (mode === 'day')
        dayWork = {
          actual: actual.crews,
          all_manual: dc.scenarios[1].unavailable ? [] : dc.scenarios[1].crews,
          drone: dc.drone_day,
          men:
            dc.facts.men_per_ha === null
              ? null
              : { per_ha: dc.facts.men_per_ha, source: dc.facts.men_per_ha_source, needed: dc.facts.men_needed_by_hand, ha: dc.facts.total_ha }
        };
      tot.Manual.ha += dc.facts.manual_ha;
      tot.Manual.events += dc.facts.manual_events;
      tot.Manual.men += dc.facts.manual_men;
      tot.Manual.hours += actual.manual_hours || 0;
      tot.Drone.hours += actual.helper_hours || 0;
      tot.Manual.material += dc.facts.material_manual;
      tot.Manual.parts.push(
        actual.parts.filter(function (x) {
          return x.method === 'Manual';
        })
      );
      tot.Drone.ha += dc.facts.drone_ha;
      tot.Drone.events += dc.facts.drone_events;
      tot.Drone.material += dc.facts.material_drone;
      tot.Drone.parts.push(
        actual.parts.filter(function (x) {
          return x.method === 'Drone';
        })
      );
      if (dc.drone_day) {
        tot.Drone.helpers += dc.drone_day.workers;
        tot.Drone.km += dc.drone_day.km;
        if (dc.drone_day.km_estimated || dc.drone_day.workers_estimated) tot.Drone.estimated = true;
      }
      if (!dc.scenarios[1].unavailable) {
        compared++;
        dc.scenarios.forEach(function (s) {
          scen[s.key].push(s);
        });
      }
    });
    const sumKey = function (list, k) {
      return list.reduce(function (t, s) {
        return t + (s[k] || 0);
      }, 0);
    };
    // man hours add up only when every day of the list knows them
    const hoursOf = function (list, k) {
      return list.length &&
        list.every(function (s) {
          return s[k] !== null && s[k] !== undefined;
        })
        ? round_(sumKey(list, k), 2)
        : null;
    };
    const scenarios = ['actual', 'all_manual', 'all_drone'].map(function (key) {
      const list = scen[key],
        parts = sumParts_(
          list.map(function (s) {
            return s.parts;
          })
        ),
        ha = sumKey(list, 'ha'),
        kind = function (m) {
          const c = parts
              .filter(function (x) {
                return x.method === m;
              })
              .reduce(function (t, x) {
                return t + x.amount;
              }, 0),
            mha = sumKey(list, m === 'Manual' ? 'manual_ha' : 'drone_ha');
          return { ha: round_(mha, 3), cost: round_(c, 2), per_ha: mha > 0 ? round_(c / mha, 2) : 0 };
        };
      const cost = parts.reduce(function (t, x) {
        return t + x.amount;
      }, 0);
      return {
        key: key,
        label: SCENARIO_LABELS[key],
        ha: round_(ha, 3),
        manual_ha: round_(sumKey(list, 'manual_ha'), 3),
        drone_ha: round_(sumKey(list, 'drone_ha'), 3),
        parts: parts,
        cost: round_(cost, 2),
        per_ha: ha > 0 ? round_(cost / ha, 2) : 0,
        manual: kind('Manual'),
        drone: kind('Drone'),
        manual_hours: hoursOf(list, 'manual_hours'),
        helper_hours: hoursOf(list, 'helper_hours'),
        man_hours: hoursOf(list, 'man_hours'),
        persons: round_(sumKey(list, 'persons'), 2),
        helpers: round_(sumKey(list, 'helpers'), 2),
        persons_total: round_(sumKey(list, 'persons_total'), 2)
      };
    });
    const methods = {};
    ['Manual', 'Drone'].forEach(function (m) {
      const t = tot[m],
        parts = sumParts_(t.parts);
      const cost =
        parts.reduce(function (x, y) {
          return x + y.amount;
        }, 0) + t.material;
      methods[m] = {
        ha: round_(t.ha, 3),
        events: t.events,
        fields: fieldList(m),
        parts: parts,
        material: round_(t.material, 2),
        cost: round_(cost, 2),
        per_ha: t.ha > 0 ? round_(cost / t.ha, 2) : 0
      };
    });
    methods.Manual.men = tot.Manual.men;
    methods.Manual.man_hours = round_(tot.Manual.hours, 2);
    methods.Drone.man_hours = round_(tot.Drone.hours, 2);
    methods.Drone.helpers = round_(tot.Drone.helpers, 2);
    methods.Drone.km = round_(tot.Drone.km, 1);
    methods.Drone.estimated = tot.Drone.estimated;
    return {
      mode: mode,
      from: per.from,
      to: per.to,
      today: today,
      days_with_spraying: dates.length,
      days_compared: compared,
      days_not_compared: dates.length - compared,
      total_ha: round_(tot.Manual.ha + tot.Drone.ha, 3),
      leaf_kg_per_worker: norm,
      methods: methods,
      scenarios: scenarios,
      workings: dayWork,
      warnings: warnings
    };
  });
}

// ---- DayView.gs
/** The DAILY RESULTS screen (task monitor.day): what one day of the operation gave, drone beside manual. No graphs, no periods: one day's figures, and the user can open any past day.
 *
 *  PLUCKING (LeafRecords of the day): fields, hectares plucked and kg of green leaf, yield = kg / ha. SPRAYING (SprayRecords of the day): fields and hectares sprayed.
 *  Both are shown per method, per division and per field (the estate total on top).
 *  COST OF THE DAY, the same fundamental approach as the KPI dashboard (a total over a total) but for this one day:
 *    DRONE   cost per ha = (drone charge + helper wage + fuel + foliar material of the drone events) / drone ha.
 *    MANUAL  labour: men of the day and hectares of the day give the average ha each man covered; his first norm ha (0.5) earn the daily wage, every ha beyond the norm the extra rate;
 *            (each manual event is one CREW: its men share its hectares, and the pay of the crews is added up; the same as the KPI dashboard) that pay x the men = the labour cost; / ha = labour cost per ha. The material is the kg of each compound used (summed over the day's manual events) x its price,
 *            added up and / ha. Man hours per ha = (men x hours of each crew) / ha; for the drone, the helpers' hours / ha (the pilot is hired).
 *  Every price and wage is the one in force on that day (dated parameters, DayCosts.gs costParams_). */

const DAYVIEW_COMPOUNDS = ['Zinc', 'Epsom salt', 'Wuxal', 'Urea', 'T65'];

/** Group a day's records (each {field_id, ha, kg?}) by division and field for one method. */
function dayGroup_(rows, idx, withKg) {
  const byDiv = {};
  rows.forEach(function (r) {
    const f = idx[r.field_id] || {},
      dn = f.division || 'Other';
    const d = byDiv[dn] || (byDiv[dn] = { name: dn, seq: f.division_seq || 0, fields: {}, ha: 0, kg: 0 });
    const x =
      d.fields[r.field_id] ||
      (d.fields[r.field_id] = { field_id: r.field_id, label: f.code ? fieldLabel_(f) : r.field_id, code: f.code ? String(f.code) : r.field_id, seq: f.seq || 0, ha: 0, kg: 0 });
    x.ha += r.ha;
    if (r.manual) x.manual = true; // a drone field sprayed by the manual crew (released): the screen says so
    x.kg += r.kg || 0;
    d.ha += r.ha;
    d.kg += r.kg || 0;
  });
  const part = function (o) {
    const out = { ha: round_(o.ha, 3) };
    if (withKg) {
      out.kg = round_(o.kg, 1);
      out.yield_kg = o.ha > 0 ? round_(o.kg / o.ha, 1) : null;
    }
    return out;
  };
  const divisions = Object.keys(byDiv)
    .map(function (k) {
      return byDiv[k];
    })
    .sort(function (a, b) {
      return a.seq - b.seq || (a.name < b.name ? -1 : 1);
    })
    .map(function (d) {
      const fields = Object.keys(d.fields)
        .map(function (k) {
          return d.fields[k];
        })
        .sort(function (a, b) {
          return a.seq - b.seq || (a.label < b.label ? -1 : 1);
        })
        .map(function (x) {
          const o = part(x);
          o.field_id = x.field_id;
          o.label = x.label;
          if (x.manual) o.manual = true;
          o.code = x.code; // the field's own code: the screen lists fields under their division, so it does not repeat the division's name
          return o;
        });
      const o = part(d);
      o.name = d.name;
      o.field_count = fields.length;
      o.fields = fields;
      return o;
    });
  const tot = { ha: 0, kg: 0 },
    seen = {};
  rows.forEach(function (r) {
    tot.ha += r.ha;
    tot.kg += r.kg || 0;
    seen[r.field_id] = true;
  });
  const out = part(tot);
  out.field_count = Object.keys(seen).length;
  out.divisions = divisions;
  return out;
}

/** The daily results of one date. */
/** A hook for timing the steps of dayView_ (the owner's timeDayView() in the editor sets it; null in normal use). */
let DAYVIEW_MARK_ = null;
function dvMark_(label) {
  if (DAYVIEW_MARK_) DAYVIEW_MARK_(label);
}
function api_dayView(token, date) {
  return wrap_(function () {
    const c = authz_(token, ['monitor.day', 'division.home']); // a Field Officer sees the Today of the own division(s) through Division home
    dvMark_('login and role check');
    return dayView_(date, c);
  });
}
/** c = the caller (authz_). Only the Admin gets the COST of the day (the cost never leaves the server for anybody else); a role limited to its own fields sees only those fields. */
function dayView_(date, c) {
  {
    const own = !!c && !c.isAdmin && c.role.field_scope === 'assigned';
    const pilot = !!c && !c.isAdmin && c.role.role_type === 'pilot'; // the drone pilot sees the DRONE SPRAYING of the day only (no plucking, no manual figures)
    const today = todayStr_(),
      d = String(date || today);
    if (!isDate_(d)) fail_('Choose a date.', 'VALIDATION');
    if (d > today) fail_('That day has not come yet.', 'VALIDATION');
    const idx = fieldIndex_();
    dvMark_('fields, divisions, staff');
    const mine = function (r) {
      return !own || (idx[r.field_id] && inScope_(c, idx[r.field_id]));
    };
    const spray = dbWhereDate_(SHEETS.SPRAY, d).filter(function (r) {
      return r.status === 'Active' && (r.method === 'Drone' || (r.method === 'Manual' && !pilot)) && Number(r.area_ha) > 0 && mine(r);
    });
    const leaf = dbWhereDate_(SHEETS.LEAF, d).filter(function (r) {
      return !pilot && r.status === 'Active' && (r.method === 'Drone' || r.method === 'Manual') && Number(r.area_ha) > 0 && mine(r);
    });
    dvMark_('spray and plucking rows of the day');
    const rowsOf = function (list, method, withKg) {
      return list
        .filter(function (r) {
          return r.method === method;
        })
        .map(function (r) {
          return { field_id: r.field_id, ha: Number(r.area_ha) || 0, kg: withKg ? Number(r.kg) || 0 : 0, manual: isByManual_(r) };
        });
    };
    const out = { date: d, today: today, pluck: {}, spray: {}, cost: {}, warnings: [] };
    ['Drone', 'Manual'].forEach(function (m) {
      out.pluck[m.toLowerCase()] = dayGroup_(rowsOf(leaf, m, false), idx, false); // plucked hectares only: weights are not part of the daily results
      out.spray[m.toLowerCase()] = dayGroup_(rowsOf(spray, m, false), idx, false);
    });

    dvMark_('grouping');
    if (c && !c.isAdmin) {
      out.cost = null; // plucking and spraying only: the cost is for the Admin
      return out;
    }
    // ---- the cost of the day
    // only this day's events are read: the cost of the day (the `actual` scenario) does not depend on other days
    const events = dbWhereDate_(SHEETS.SPRAY_EVENTS, d).filter(function (e) {
      return e.status === 'Active';
    });
    dvMark_('spray events of the day');
    const costEv = costEvents_(events); // (a drone part sprayed by the manual crew is costed as manual: no drone cost that day for it)
    const dc = dayCosts_(d, costEv, manualDays_(costEv)),
      a = dc.scenarios[0],
      f = dc.facts,
      notes = [],
      p = costParams_(d, notes),
      rates = costRates_()(d);
    dvMark_('day cost model (dayCosts_, parameters)');
    out.warnings = dc.warnings;
    const day = costEv.filter(function (e) {
      return e.date === d;
    });
    const partsOf = function (m) {
      return a.parts
        .filter(function (x) {
          return x.method === m;
        })
        .map(function (x) {
          return { label: x.label, amount: x.amount };
        });
    };
    const perHa = function (v, ha) {
      return ha > 0 ? round_(v / ha, 2) : null;
    };
    // the compounds: kg of each over the day's events of one method x the price of the day
    const compounds = function (method) {
      const kg = {};
      DAYVIEW_COMPOUNDS.forEach(function (n) {
        kg[n] = 0;
      });
      day.forEach(function (e) {
        if (e.method !== method) return;
        const mix = mixOf_(e);
        if (!mix)
          kg.Zinc += Number(e.kg_applied) || 0; // an older event with one total kg is priced as Zinc (foliarCost_)
        else
          mix.forEach(function (x) {
            kg[x.name] += x.kg;
          });
      });
      return DAYVIEW_COMPOUNDS.filter(function (n) {
        return kg[n] > 0;
      }).map(function (n) {
        const price = rates.compound[n] || 0;
        return { name: n, kg: round_(kg[n], 2), price: price, cost: round_(kg[n] * price, 2) };
      });
    };
    const droneHa = f.drone_ha,
      manHa = f.manual_ha;
    const dparts = partsOf('Drone'),
      droneOps = dparts.reduce(function (t, x) {
        return t + x.amount;
      }, 0);
    out.cost.drone = {
      ha: round_(droneHa, 3),
      events: f.drone_events,
      parts: dparts,
      material: round_(f.material_drone, 2),
      components: compounds('Drone'),
      total: round_(droneOps + f.material_drone, 2),
      per_ha: perHa(droneOps + f.material_drone, droneHa),
      operating_per_ha: perHa(droneOps, droneHa),
      material_per_ha: perHa(f.material_drone, droneHa),
      helper_hours: a.helper_hours,
      mh_per_ha: droneHa > 0 && a.helper_hours !== null ? perHa(a.helper_hours, droneHa) : null,
      estimated: !!(dc.drone_day && (dc.drone_day.km_estimated || dc.drone_day.workers_estimated))
    };
    // the manual pay of the day = the pay of each crew (each manual event is one crew: its men share its hectares), added up. This is the SAME figure the KPI dashboard uses
    // (dayCosts_ 'actual'); the crews of a day do not all cover the same area per man, so pooling them into one crew would give another (wrong) figure.
    const men = f.manual_men,
      manualOps = partsOf('Manual').reduce(function (t, x) {
        return t + x.amount;
      }, 0),
      crews = a.crews.filter(function (x) {
        return x && x.ha > 0 && x.persons > 0;
      }),
      w = crews.length === 1 ? crews[0] : workings_(men, manHa, p);
    out.cost.manual = {
      ha: round_(manHa, 3),
      events: f.manual_events,
      men: men,
      workings: w,
      labour: round_(manualOps, 2),
      labour_per_ha: perHa(manualOps, manHa),
      crews: crews,
      material: round_(f.material_manual, 2),
      components: compounds('Manual'),
      material_per_ha: perHa(f.material_manual, manHa),
      total: round_(manualOps + f.material_manual, 2),
      per_ha: perHa(manualOps + f.material_manual, manHa),
      man_hours: a.manual_hours,
      mh_per_ha: manHa > 0 && a.manual_hours !== null ? perHa(a.manual_hours, manHa) : null
    };
    dvMark_('assembling the answer');
    return out;
  }
}

/** For the OWNER, from the editor: how long each step of the Daily results call takes on the real sheet. Run timeDayView, then read the execution log. */
function timeDayView() {
  ['2025-11-14', '2026-03-10', todayStr_()].forEach(function (d) {
    const marks = [];
    let t = Date.now();
    const t0 = t;
    DAYVIEW_MARK_ = function (label) {
      const n = Date.now();
      marks.push(label + ': ' + (n - t) + ' ms');
      t = n;
    };
    try {
      wrap_(function () {
        const u = dbAll_(SHEETS.USERS).filter(function (x) {
          return x.active;
        })[0];
        dvMark_('first sheet read (staff)');
        ctxOfUser_(u.user_id, 'x');
        dvMark_('login and role check');
        dayView_(d);
      });
    } finally {
      DAYVIEW_MARK_ = null;
    }
    console.log(d + ' total ' + (Date.now() - t0) + ' ms | ' + marks.join(' | '));
  });
}

// ---- Division.gs
/** The DIVISION HOME dashboard: for one day, what was plucked and sprayed on the fields a person is responsible for, by division.
 *  Plucking (one card): fields, plucked ha, green leaf kg. Spraying (two cards side by side, Manual | Drone): area, crew (men, or drones + EPP helpers + km), the chemicals used in kg,
 *  with the totals of the division on top and the fields below. Read only.
 */

const DIV_COMPOUNDS = ['zinc', 'epsom', 'wuxal', 'fourth'];

/** Add one spray line (a field's share of an event) to a field row and to the totals of the method. */
function divAddSprayLine_(blk, f, l) {
  const ha = Number(l.area_ha) || 0;
  blk.ha += ha;
  const row =
    blk.byField[l.field_id] ||
    (blk.byField[l.field_id] = {
      field_id: l.field_id,
      code: f.code,
      name: f.name || '',
      field_ha: f.area_ha,
      part_ha: partHa_(f, l.method),
      ha: 0,
      pct_total: 0,
      kg: 0,
      zinc: 0,
      epsom: 0,
      wuxal: 0,
      fourth: 0,
      events: 0
    });
  row.ha += ha;
  if (isByManual_(l)) row.manual = true; // a drone part sprayed by the manual crew (a released field)
  row.events++;
  row.pct_total = Math.max(row.pct_total, Number(l.pct_total) || 0);
  row.kg += Number(l.kg_applied) || 0;
  DIV_COMPOUNDS.forEach(function (k) {
    const v = Number(l[k + '_kg']) || 0;
    row[k] += v;
    blk.mix[k] += v;
  });
  if (l.fourth_name) blk.fourth_name = l.fourth_name;
  blk.kg += Number(l.kg_applied) || 0;
}

function divMethodBlock_(partTotal) {
  return {
    ha: 0,
    kg: 0,
    mix: { zinc: 0, epsom: 0, wuxal: 0, fourth: 0 },
    fourth_name: '',
    byField: {},
    events: [],
    part_ha: partTotal
  };
}

function divShapeBlock_(blk) {
  const rows = Object.keys(blk.byField)
    .map(function (k) {
      const r = blk.byField[k];
      return {
        field_id: r.field_id,
        code: r.code,
        name: r.name,
        field_ha: round_(r.field_ha, 3),
        part_ha: round_(r.part_ha, 3),
        ha: round_(r.ha, 3),
        pct_total: round_(r.pct_total, 1),
        kg: round_(r.kg, 2),
        zinc: round_(r.zinc, 2),
        epsom: round_(r.epsom, 2),
        wuxal: round_(r.wuxal, 2),
        fourth: round_(r.fourth, 2),
        events: r.events,
        manual: !!r.manual
      };
    })
    .sort(function (a, b) {
      return a.code < b.code ? -1 : a.code > b.code ? 1 : 0;
    });
  let men = 0;
  blk.events.forEach(function (e) {
    men += Number(e.men) || 0;
  });
  const fig = droneDayFigures_(blk.events), // (a Manual block has no Drone event: all zero)
    drones = fig.drones,
    helpers = fig.helpers,
    km = fig.km,
    helpersTold = fig.helpersTold,
    kmTold = fig.kmTold;
  const hours = blk.events.reduce(function (t, e) {
    return t + (Number(e.hours) || 0);
  }, 0);
  return {
    reported: blk.events.length > 0,
    events: blk.events.length,
    manual_events: blk.events.filter(isByManual_).length, // events of drone fields sprayed by the manual crew (the men and hours above are theirs)
    event_ids: blk.events.map(function (e) {
      return e.event_id;
    }),
    ha: round_(blk.ha, 3),
    fields: rows.length,
    part_ha: round_(blk.part_ha, 3),
    day_pct: blk.part_ha > 0 ? round_((blk.ha / blk.part_ha) * 100, 1) : 0,
    men: men,
    drones: drones,
    helpers: helpersTold ? helpers : null,
    km: kmTold ? round_(km, 1) : null,
    hours: round_(hours, 2),
    ha_per_hr: hours > 0 ? round_(blk.ha / hours, 2) : null,
    kg: round_(blk.kg, 2),
    kg_per_ha: blk.ha > 0 ? round_(blk.kg / blk.ha, 2) : null,
    mix: [
      { name: 'Zinc', kg: round_(blk.mix.zinc, 2) },
      { name: 'Epsom salt', kg: round_(blk.mix.epsom, 2) },
      { name: 'Wuxal', kg: round_(blk.mix.wuxal, 2) },
      { name: blk.fourth_name || 'Urea or T65', kg: round_(blk.mix.fourth, 2) }
    ],
    rows: rows
  };
}

/** Division home: the plucking and spraying of one day for the fields this person is responsible for, division by division. */
function api_divisionDay(token, date) {
  return wrap_(function () {
    const c = authz_(token, ['division.home']);
    const today = todayStr_(),
      day = date ? String(date) : today;
    if (!isDate_(day)) fail_('Choose a valid date.', 'VALIDATION');
    const idx = fieldIndex_();
    const mine = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .filter(function (f) {
        return f.active && inScope_(c, f);
      });
    const divs = {};
    mine.forEach(function (f) {
      const d =
        divs[f.division_id] ||
        (divs[f.division_id] = {
          division_id: f.division_id,
          name: f.division,
          seq: f.division_seq,
          fields: [],
          pluck: { byField: {}, ha: 0, kg: 0 },
          spray: { Drone: divMethodBlock_(0), Manual: divMethodBlock_(0) }
        });
      d.fields.push(f);
      METHODS.forEach(function (m) {
        d.spray[m].part_ha += partHa_(f, m);
      });
    });
    // plucking of the day
    dbAll_(SHEETS.LEAF).forEach(function (r) {
      if (r.status !== 'Active' || r.date !== day) return;
      const f = idx[r.field_id];
      if (!f || !divs[f.division_id]) return;
      const p = divs[f.division_id].pluck,
        row =
          p.byField[r.field_id] ||
          (p.byField[r.field_id] = { field_id: r.field_id, code: f.code, name: f.name || '', field_ha: f.area_ha, ha: 0, parts: 0 });
      row.ha += Number(r.area_ha) || 0;
      row.parts++;
      p.ha += Number(r.area_ha) || 0;
    });
    // spraying of the day: the events (crew) and their lines (fields, ha, chemicals)
    const events = dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
      return e.status === 'Active' && e.date === day;
    });
    const evById = {};
    events.forEach(function (e) {
      evById[e.event_id] = e;
    });
    const seenEvent = {};
    dbAll_(SHEETS.SPRAY).forEach(function (l) {
      if (l.status !== 'Active' || l.date !== day) return;
      const f = idx[l.field_id];
      if (!f || !divs[f.division_id]) return;
      const blk = divs[f.division_id].spray[l.method];
      if (!blk) return;
      divAddSprayLine_(blk, f, l);
      const e = evById[l.event_id];
      if (e && !seenEvent[l.event_id + '|' + f.division_id]) {
        seenEvent[l.event_id + '|' + f.division_id] = true;
        blk.events.push(e); // the crew of an event counts for the division of its first line
      }
    });
    const list = Object.keys(divs)
      .map(function (k) {
        return divs[k];
      })
      .sort(function (a, b) {
        return a.seq - b.seq;
      })
      .map(function (d) {
        const rows = Object.keys(d.pluck.byField)
          .map(function (k) {
            const r = d.pluck.byField[k];
            return {
              field_id: r.field_id,
              code: r.code,
              name: r.name,
              field_ha: round_(r.field_ha, 3),
              ha: round_(r.ha, 3)
            };
          })
          .sort(function (a, b) {
            return a.code < b.code ? -1 : a.code > b.code ? 1 : 0;
          });
        return {
          division_id: d.division_id,
          name: d.name,
          fields: d.fields.length,
          area_ha: round_(
            d.fields.reduce(function (t, f) {
              return t + (f.area_ha > 0 ? f.area_ha : 0);
            }, 0),
            2
          ),
          pluck: {
            reported: rows.length > 0,
            fields: rows.length,
            ha: round_(d.pluck.ha, 3),
            rows: rows
          },
          spray: { Manual: divShapeBlock_(d.spray.Manual), Drone: divShapeBlock_(d.spray.Drone) }
        };
      });
    return { date: day, today: today, divisions: list };
  });
}

// ---- Estate.gs
/** Estate structure: one estate -> divisions -> fields. The admin enters counts; fields are generated, then filled in.
 *  A field code is unique within its division (every division can have a "1VP"); the field_id is the estate-wide key. */
function fieldLabel_(f) {
  return (f.division ? f.division + ' ' : '') + f.code;
}

function fieldComplete_(f) {
  return !!(f.active && f.area_ha > 0 && f.last_prune_date && f.tea_type && f.method);
}

/** Work out a field's drone / manual split. drone_ha is the part of the field sprayed by drone, the rest is sprayed by hand.
 *  A field whose drone_ha was never entered but has the older single "method" keeps meaning: Drone = all drone, Manual = none.
 *  Sets f.drone_ha, f.manual_ha (both '' until known) and f.method = Drone / Manual / Mixed ('' until known). */
function normField_(f) {
  const area = f.area_ha > 0 ? f.area_ha : 0;
  let d = f.drone_ha;
  if (d === '' || d === undefined || d === null) d = f.method === 'Drone' ? area || '' : f.method === 'Manual' ? 0 : '';
  if (d === '' || !area) {
    f.drone_ha = d;
    f.manual_ha = '';
    if (area || (f.method !== 'Drone' && f.method !== 'Manual')) f.method = '';
    return f;
  } // no area yet: an older single method is kept as a hint
  d = Math.max(0, Math.min(d, area));
  if (d < ROUND_TOL) d = 0;
  else if (area - d < ROUND_TOL) d = area; // a sliver counts as none / all (also when a field is saved: cleanFieldRow_)
  f.drone_ha = round_(d, 3);
  f.manual_ha = round_(area - d, 3);
  f.method = d === 0 ? 'Manual' : d === area ? 'Drone' : 'Mixed';
  return f;
}
/** All fields, with the drone / manual split worked out. */
function fieldsAll_() {
  return dbAll_(SHEETS.FIELDS).map(normField_);
}
/** The part of a field (ha) that is sprayed with one method: 'Drone' or 'Manual'. */
function partHa_(f, method) {
  const v = method === 'Drone' ? f.drone_ha : f.manual_ha;
  return v > 0 ? v : 0;
}
/** The size of the plot whose green leaf is weighed in each part (drone / manual) of a yield sample field: exactly 1 ha, so the kg weighed is kg per ha for that plucking round. */
const SAMPLE_PLOT_HA = 1;
/** A field can be the yield sample of its division when it is active and BOTH its drone part and its manual part hold the 1 ha plot (each part is at least 1 ha). */
function sampleEligible_(f) {
  return !!(f && f.active && partHa_(f, 'Drone') >= SAMPLE_PLOT_HA - AREA_TOL && partHa_(f, 'Manual') >= SAMPLE_PLOT_HA - AREA_TOL);
}
/** The whole divisions assigned to a user account (a comma list in Users.division_ids). */
function userDivisions_(u) {
  return String((u && u.division_ids) || '')
    .split(',')
    .map(function (s) {
      return s.trim();
    })
    .filter(Boolean);
}
/** May this account record on / see this field? (Server-side rule; the app also hides other fields.) */
function inScope_(c, f) {
  if (c.isAdmin || c.role.field_scope === 'all') return true;
  if (c.role.field_scope === 'drone') return partHa_(f, 'Drone') > 0;
  return f.afo_user_id === c.user.user_id || userDivisions_(c.user).indexOf(f.division_id) >= 0; // the fields ticked for this account, or every field of a division assigned to it
}
function padNum_(n, w) {
  let s = String(n);
  while (s.length < w) s = '0' + s;
  return s;
}

/** Fields indexed by id, with division name and AFO name joined. */
function fieldIndex_() {
  const divs = {};
  dbAll_(SHEETS.DIVISIONS).forEach(function (d) {
    divs[d.division_id] = d;
  });
  const users = {};
  dbAll_(SHEETS.USERS).forEach(function (u) {
    users[u.user_id] = u;
  });
  const byId = {};
  fieldsAll_().forEach(function (f) {
    const d = divs[f.division_id] || {};
    f.division = d.name || '';
    f.division_seq = d.seq || 0;
    const u = users[f.afo_user_id];
    f.afo_name = u ? u.display_name : '';
    f.afo_active = u ? !!u.active : false;
    byId[f.field_id] = f;
  });
  return byId;
}

/** Every active field of the estate by division with its drone / manual split: Drone (all drone), Manual (all by hand) or Mixed. Read only; for the screens that show the estate's layout (the pilot's Field breakdown). */
function api_fieldBreakdown(token) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.drone', 'foliar.manual', 'monitor.day', 'monitor.daily', 'estate.manage']);
    const own = !c.role.is_admin && c.role.field_scope === 'assigned'; // a Field Officer sees the fields of their own division(s) only
    const idx = fieldIndex_();
    const fields = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .filter(function (f) {
        return f.active && (!own || inScope_(c, f));
      })
      .sort(function (a, b) {
        return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
      });
    const by = {},
      order = [],
      sum = { Drone: 0, Manual: 0, Mixed: 0, fields: 0, ha: 0, drone_ha: 0, manual_ha: 0 };
    fields.forEach(function (f) {
      const key = f.division_id || '';
      if (!by[key]) {
        by[key] = { division: f.division || 'No division', fields: [], Drone: 0, Manual: 0, Mixed: 0, ha: 0, drone_ha: 0, manual_ha: 0 };
        order.push(key);
      }
      const d = by[key],
        cls = f.method || 'Unknown',
        area = Number(f.area_ha) || 0,
        dr = Number(f.drone_ha) || 0,
        ma = Number(f.manual_ha) || 0;
      d.fields.push({ field_id: f.field_id, code: f.code, name: f.name || '', area_ha: area, drone_ha: dr, manual_ha: ma, method: cls });
      if (d[cls] !== undefined) d[cls]++;
      d.ha += area;
      d.drone_ha += dr;
      d.manual_ha += ma;
      if (sum[cls] !== undefined) sum[cls]++;
      sum.fields++;
      sum.ha += area;
      sum.drone_ha += dr;
      sum.manual_ha += ma;
    });
    ['ha', 'drone_ha', 'manual_ha'].forEach(function (k) {
      sum[k] = round_(sum[k], 2);
    });
    return {
      divisions: order.map(function (k) {
        const d = by[k];
        ['ha', 'drone_ha', 'manual_ha'].forEach(function (x) {
          d[x] = round_(d[x], 2);
        });
        return d;
      }),
      totals: sum
    };
  });
}

function api_getEstate(token) {
  return wrap_(function () {
    authz_(token, ['estate.manage', 'users.manage']);
    const estate = dbAll_(SHEETS.ESTATE)[0] || null;
    const idx = fieldIndex_();
    const fields = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .sort(function (a, b) {
        return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
      });
    const divisions = dbAll_(SHEETS.DIVISIONS)
      .sort(function (a, b) {
        return a.seq - b.seq;
      })
      .map(function (d) {
        const mine = fields.filter(function (f) {
          return f.division_id === d.division_id;
        });
        return {
          division_id: d.division_id,
          name: d.name,
          seq: d.seq,
          active: d.active,
          field_count: mine.length,
          complete_count: mine.filter(fieldComplete_).length,
          assigned_count: mine.filter(function (f) {
            return !!f.afo_user_id;
          }).length
        };
      });
    return {
      estate: estate ? { estate_id: estate.estate_id, name: estate.name } : null,
      divisions: divisions,
      fields: fields.map(function (f) {
        return {
          field_id: f.field_id,
          division_id: f.division_id,
          division: f.division,
          seq: f.seq,
          code: f.code,
          name: f.name,
          area_ha: f.area_ha,
          last_prune_date: f.last_prune_date,
          tea_type: f.tea_type,
          method: f.method,
          drone_ha: f.drone_ha,
          manual_ha: f.manual_ha,
          afo_user_id: f.afo_user_id,
          afo_name: f.afo_name,
          afo_active: f.afo_active,
          active: f.active,
          sample: !!f.sample,
          sample_ok: sampleEligible_(f),
          complete: fieldComplete_(f)
        };
      })
    };
  });
}

function api_createEstate(token, p) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    p = p || {};
    const name = cleanText_(p.name, 80, 'Estate name', true);
    const n = cleanNum_(p.division_count, 'Number of divisions', { required: true, min: 1, max: 30, int: true });
    return withLock_(function () {
      if (dbAll_(SHEETS.ESTATE).length) fail_('The estate already exists.', 'VALIDATION');
      const now = nowIso_();
      dbAppend_(SHEETS.ESTATE, [{ estate_id: newId_('EST'), name: name, created_at: now }]);
      const divs = [];
      for (let i = 1; i <= n; i++) divs.push({ division_id: newId_('DIV'), name: 'Division ' + i, seq: i, active: true, created_at: now });
      dbAppend_(SHEETS.DIVISIONS, divs);
      audit_(c.user.username, 'ESTATE_CREATE', 'estate', '', { name: name, divisions: n });
      return true;
    });
  });
}

function api_renameEstate(token, name) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    const nm = cleanText_(name, 80, 'Estate name', true);
    return withLock_(function () {
      const e = dbAll_(SHEETS.ESTATE)[0];
      if (!e) fail_('Create the estate first.', 'VALIDATION');
      dbUpdate_(SHEETS.ESTATE, e._row, { name: nm });
      audit_(c.user.username, 'ESTATE_RENAME', 'estate', e.estate_id, { name: nm });
      return true;
    });
  });
}

function api_addDivisions(token, count) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    const n = cleanNum_(count, 'Number of divisions', { required: true, min: 1, max: 30, int: true });
    return withLock_(function () {
      if (!dbAll_(SHEETS.ESTATE).length) fail_('Create the estate first.', 'VALIDATION');
      const divs = dbAll_(SHEETS.DIVISIONS);
      if (divs.length + n > 60) fail_('Too many divisions.', 'VALIDATION');
      let seq = divs.reduce(function (m, d) {
        return Math.max(m, d.seq);
      }, 0);
      const add = [];
      for (let i = 0; i < n; i++) {
        seq++;
        add.push({ division_id: newId_('DIV'), name: 'Division ' + seq, seq: seq, active: true, created_at: nowIso_() });
      }
      dbAppend_(SHEETS.DIVISIONS, add);
      audit_(c.user.username, 'DIVISIONS_ADD', 'division', '', { added: n });
      return n;
    });
  });
}

function api_saveDivision(token, d) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    d = d || {};
    const name = cleanText_(d.name, 60, 'Division name', true);
    return withLock_(function () {
      const rows = dbAll_(SHEETS.DIVISIONS);
      const cur = rows.filter(function (r) {
        return r.division_id === d.division_id;
      })[0];
      if (!cur) fail_('Division not found.', 'VALIDATION');
      if (
        rows.some(function (r) {
          return r.name.toLowerCase() === name.toLowerCase() && r.division_id !== cur.division_id;
        })
      )
        fail_('Another division has this name.', 'VALIDATION');
      const active = d.active === undefined ? cur.active !== false : d.active !== false; // a request that does not say keeps the division as it is
      dbUpdate_(SHEETS.DIVISIONS, cur._row, { name: name, active: active });
      audit_(c.user.username, 'DIVISION_UPDATE', 'division', cur.division_id, { name: name, active: active });
      return true;
    });
  });
}

/** Generate N blank fields in a division. They are filled in afterwards (area, last prune date, VP/SD, drone area). */
function api_addFields(token, divisionId, count) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    const n = cleanNum_(count, 'Number of fields', { required: true, min: 1, max: 300, int: true });
    return withLock_(function () {
      const div = dbAll_(SHEETS.DIVISIONS).filter(function (d) {
        return d.division_id === divisionId;
      })[0];
      if (!div) fail_('Division not found.', 'VALIDATION');
      const all = dbAll_(SHEETS.FIELDS);
      if (all.length + n > 2000) fail_('Too many fields.', 'VALIDATION');
      const codes = {};
      all.forEach(function (f) {
        if (f.division_id === divisionId) codes[f.code.toLowerCase()] = true;
      });
      let seq = all
        .filter(function (f) {
          return f.division_id === divisionId;
        })
        .reduce(function (m, f) {
          return Math.max(m, f.seq);
        }, 0);
      const add = [],
        now = nowIso_();
      for (let i = 0; i < n; i++) {
        let code;
        do {
          seq++;
          code = 'D' + div.seq + '-' + padNum_(seq, 2);
        } while (codes[code.toLowerCase()]);
        codes[code.toLowerCase()] = true;
        add.push({
          field_id: newId_('FLD'),
          division_id: divisionId,
          seq: seq,
          code: code,
          name: '',
          area_ha: '',
          last_prune_date: '',
          tea_type: '',
          method: '',
          drone_ha: '',
          afo_user_id: '',
          sample: false,
          active: true,
          created_at: now,
          updated_at: now
        });
      }
      dbAppend_(SHEETS.FIELDS, add);
      audit_(c.user.username, 'FIELDS_ADD', 'field', divisionId, { division: div.name, added: n });
      return n;
    });
  });
}

/** Add ONE field with its details (code, name, area, drone area; the rest of the area is sprayed by hand). A blank drone area means all by hand. */
function api_addField(token, divisionId, r) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    r = r || {};
    return withLock_(function () {
      const div = dbAll_(SHEETS.DIVISIONS).filter(function (d) {
        return d.division_id === divisionId;
      })[0];
      if (!div) fail_('Division not found.', 'VALIDATION');
      const area = cleanNum_(r.area_ha, 'Area (ha)', { required: true, gt: 0, max: 1000 });
      const cl = cleanFieldRow_(
        Object.assign({}, r, { area_ha: area, drone_ha: r.drone_ha === '' || r.drone_ha === undefined || r.drone_ha === null ? 0 : r.drone_ha })
      );
      const all = dbAll_(SHEETS.FIELDS);
      if (all.length >= 2000) fail_('Too many fields.', 'VALIDATION');
      if (
        all.some(function (f) {
          return f.division_id === divisionId && String(f.code).toLowerCase() === cl.code.toLowerCase();
        })
      )
        fail_('Code "' + cl.code + '" is already used in this division.', 'VALIDATION');
      const seq =
          all
            .filter(function (f) {
              return f.division_id === divisionId;
            })
            .reduce(function (m, f) {
              return Math.max(m, f.seq);
            }, 0) + 1,
        now = nowIso_(),
        id = newId_('FLD');
      dbAppend_(SHEETS.FIELDS, [
        {
          field_id: id,
          division_id: divisionId,
          seq: seq,
          code: cl.code,
          name: cl.name,
          area_ha: cl.area_ha,
          last_prune_date: cl.last_prune_date,
          tea_type: cl.tea_type,
          method: '',
          afo_user_id: '',
          drone_ha: cl.drone_ha,
          sample: false,
          active: true,
          created_at: now,
          updated_at: now
        }
      ]);
      audit_(c.user.username, 'FIELD_ADD', 'field', id, { division: div.name, code: cl.code, area_ha: cl.area_ha, drone_ha: cl.drone_ha });
      return { field_id: id };
    });
  });
}

/** A field leaves the drone plan (deleted or made inactive): its template blocks and its stamps go too. Ticking Active again does not bring them back: load the plan file again. */
/** YIELD SAMPLE FIELDS: the admin picks ONE field in each division (fieldId '' = none). Its drone part and its manual part must each hold the 1 ha plot (>= 1 ha). The AFO(s) who record plucking
 *  on that field then also enter the green leaf weight of the plot: the kg of the 1 ha plot of a plucking round, i.e. the yield per ha of that round, for the drone part or the manual part. */
function api_setSampleField(token, divisionId, fieldId) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    return withLock_(function () {
      const div = dbAll_(SHEETS.DIVISIONS).filter(function (d) {
        return d.division_id === String(divisionId || '');
      })[0];
      if (!div) fail_('Division not found.', 'VALIDATION');
      const fields = fieldsAll_().filter(function (f) {
        return f.division_id === div.division_id;
      });
      const pick = String(fieldId || '');
      let target = null;
      if (pick) {
        target = fields.filter(function (f) {
          return f.field_id === pick;
        })[0];
        if (!target) fail_('That field is not in ' + div.name + '.', 'VALIDATION');
        if (!sampleEligible_(target))
          fail_(
            'Field ' + target.code + ' cannot be the yield sample: its drone part (' + (partHa_(target, 'Drone') || 0) + ' ha) and its manual part (' + (partHa_(target, 'Manual') || 0) +
              ' ha) must each be at least ' + SAMPLE_PLOT_HA + ' ha.',
            'VALIDATION'
          );
      }
      const patches = [];
      fields.forEach(function (f) {
        const want = !!target && f.field_id === target.field_id;
        if (!!f.sample !== want) patches.push({ row: f._row, patch: { sample: want, updated_at: nowIso_() } });
      });
      if (patches.length) {
        ensureFieldsHeader_();
        dbUpdateMany_(SHEETS.FIELDS, patches);
      }
      audit_(c.user.username, 'SAMPLE_FIELD', 'division', div.division_id, { division: div.name, field: target ? target.code : '' });
      return { division_id: div.division_id, field_id: target ? target.field_id : '' };
    });
  });
}
/** The Fields sheet may have been made before the `sample` column existed: give its header cell a name (cosmetic; the app reads columns by position). */
function ensureFieldsHeader_() {
  const sh = sheet_(SHEETS.FIELDS),
    i = SCHEMA.Fields.indexOf('sample') + 1;
  if (sh.getMaxColumns() < i) sh.insertColumnsAfter(sh.getMaxColumns(), i - sh.getMaxColumns());
  const cell = sh.getRange(1, i, 1, 1);
  if (cell.getValues()[0][0] === '') cell.setValues([['sample']]).setFontWeight('bold');
}

function retirePlanBlocks_(fieldId, status) {
  [SHEETS.TEMPLATE, SHEETS.STAMPS].forEach(function (name) {
    dbUpdateMany_(
      name,
      dbAll_(name)
        .filter(function (x) {
          return x.field_id === fieldId && x.status === 'Active';
        })
        .map(function (x) {
          return { row: x._row, patch: { status: status } };
        })
    );
  });
}

/** Remove a field. A field that never had any spray or plucking record is deleted for good (with its drone plan blocks); a field that has records is only made inactive: it disappears from the entry
 *  screens and the land, and its records stay (ticking Active again brings the field back, not its plan blocks). */
function api_removeField(token, fieldId) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    return withLock_(function () {
      const f = dbAll_(SHEETS.FIELDS).filter(function (x) {
        return x.field_id === String(fieldId || '');
      })[0];
      if (!f) fail_('Field not found.', 'VALIDATION');
      const used =
        dbAll_(SHEETS.SPRAY).some(function (l) {
          return l.field_id === f.field_id;
        }) ||
        dbAll_(SHEETS.LEAF).some(function (l) {
          return l.field_id === f.field_id;
        });
      retirePlanBlocks_(f.field_id, used ? 'Voided' : 'Removed');
      if (used) {
        dbUpdate_(SHEETS.FIELDS, f._row, { active: false, sample: false, updated_at: nowIso_() }); // (a retired field is no longer a yield sample)
        audit_(c.user.username, 'FIELD_REMOVE', 'field', f.field_id, { code: f.code, deleted: false });
        return { deleted: false };
      }
      dbDeleteRow_(SHEETS.FIELDS, f._row);
      audit_(c.user.username, 'FIELD_DELETE', 'field', f.field_id, { code: f.code, deleted: true });
      return { deleted: true };
    });
  });
}

function cleanFieldRow_(r) {
  const code = cleanText_(r.code, 20, 'Field code', true);
  if (!/^[A-Za-z0-9._\- ]+$/.test(code)) fail_('Field code may use letters, digits, space, dot, dash and underscore only.', 'VALIDATION');
  const prune = String(r.last_prune_date || '').trim();
  if (prune && !isDate_(prune)) fail_('Last prune date must be a valid date.', 'VALIDATION');
  if (prune && prune > todayStr_()) fail_('Last prune date cannot be in the future.', 'VALIDATION');
  const tea = String(r.tea_type || '');
  if (tea && TEA_TYPES.indexOf(tea) < 0) fail_('Tea type must be VP or SD.', 'VALIDATION');
  const legacy = String(r.method || '');
  if (legacy && METHODS.indexOf(legacy) < 0) fail_('Spray method must be Drone or Manual.', 'VALIDATION');
  const area = round_(cleanNum_(r.area_ha, 'Area (ha)', { gt: 0, max: 1000 }), 3);
  let drone = cleanNum_(r.drone_ha, 'Drone area (ha)', { min: 0, max: 1000 });
  if (drone !== '') drone = round_(drone, 3);
  if (drone === '' && legacy && area !== '') drone = legacy === 'Drone' ? area : 0; // older form: one method for the whole field
  if (drone !== '' && area === '') fail_('Enter the field area before the drone area.', 'VALIDATION');
  if (drone !== '' && drone > area + AREA_TOL)
    fail_('The drone area (' + drone + ' ha) is more than the field area (' + area + ' ha).', 'VALIDATION');
  if (drone !== '') {
    drone = Math.min(drone, area);
    if (drone < ROUND_TOL) drone = 0;
    else if (area - drone < ROUND_TOL) drone = area;
  } // a sliver counts as none / all (normField_ does the same when reading)
  const cl = {
    code: code,
    name: cleanText_(r.name, 80, 'Field name', false),
    area_ha: area,
    last_prune_date: prune,
    tea_type: tea,
    drone_ha: drone,
    active: r.active !== false
  };
  cl.method = normField_({ area_ha: area, drone_ha: drone, method: '' }).method;
  return cl;
}

/** Save all edited rows of a division in one go (all or nothing). */
function api_saveFields(token, divisionId, rows) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    rows = Array.isArray(rows) ? rows : [];
    if (!rows.length) fail_('Nothing to save.', 'VALIDATION');
    if (rows.length > 500) fail_('Too many rows.', 'VALIDATION');
    return withLock_(function () {
      const all = fieldsAll_();
      const byId = {};
      all.forEach(function (f) {
        byId[f.field_id] = f;
      });
      const clean = [],
        seen = {},
        inList = {};
      rows.forEach(function (r) {
        inList[r.field_id] = true;
      });
      rows.forEach(function (r, i) {
        const cur = byId[r.field_id];
        if (!cur || cur.division_id !== divisionId) fail_('Row ' + (i + 1) + ': field not found in this division.', 'VALIDATION');
        let cl;
        try {
          cl = cleanFieldRow_(r);
        } catch (e) {
          if (e instanceof AppError) throw new AppError('Field ' + (cur.code || i + 1) + ': ' + e.message, e.code);
          throw e;
        }
        const key = cl.code.toLowerCase();
        if (seen[key]) fail_('Code "' + cl.code + '" is used twice in this list.', 'VALIDATION');
        seen[key] = true;
        if (
          all.some(function (f) {
            return f.division_id === divisionId && f.field_id !== cur.field_id && f.code.toLowerCase() === key && !inList[f.field_id];
          })
        ) {
          fail_('Code "' + cl.code + '" is already used in this division.', 'VALIDATION');
        }
        clean.push({ cur: cur, cl: cl });
      });
      // the area, or how much of it the drone covers, cannot change under entries already made for the field: their percentages, rounds and methods were worked out from the old areas
      const hasRecords = {};
      dbAll_(SHEETS.SPRAY).forEach(function (l) {
        if (l.status === 'Active') hasRecords[l.field_id] = true;
      });
      dbAll_(SHEETS.LEAF).forEach(function (l) {
        if (l.status === 'Active') hasRecords[l.field_id] = true;
      });
      clean.forEach(function (x) {
        const a = x.cur,
          b = x.cl;
        const moved = function (u, v) {
          return Math.abs((Number(u) || 0) - (Number(v) || 0)) > ROUND_TOL;
        };
        if (hasRecords[a.field_id] && (moved(a.area_ha, b.area_ha) || moved(a.drone_ha, b.drone_ha)))
          fail_(
            'Field ' + (a.code || '') + ' already has spray or plucking entries, worked out from its present area (' + a.area_ha + ' ha, drone ' + (a.drone_ha || 0) + ' ha). Its area or drone area cannot be changed while they exist: void those entries first.',
            'VALIDATION'
          );
      });
      // the yield sample field of a division keeps its two 1 ha plots: its areas cannot shrink below them and it cannot be made inactive while it is the sample
      clean.forEach(function (x) {
        if (!x.cur.sample) return;
        const b = x.cl,
          nf = normField_({ area_ha: b.area_ha, drone_ha: b.drone_ha, method: '' });
        const ok = b.active && partHa_(nf, 'Drone') >= SAMPLE_PLOT_HA - AREA_TOL && partHa_(nf, 'Manual') >= SAMPLE_PLOT_HA - AREA_TOL;
        if (!ok)
          fail_(
            'Field ' + x.cur.code + ' is the yield sample of its division: it must stay active with a drone part and a manual part of at least ' + SAMPLE_PLOT_HA +
              ' ha each. Choose another sample field first (Estate setup, Yield sample fields).',
            'VALIDATION'
          );
      });
      let changed = 0;
      const methodChanges = [];
      clean.forEach(function (x) {
        const a = x.cur,
          b = x.cl;
        if (
          a.code === b.code &&
          a.name === b.name &&
          a.area_ha === (b.area_ha === '' ? '' : b.area_ha) &&
          a.last_prune_date === b.last_prune_date &&
          a.tea_type === b.tea_type &&
          a.method === b.method &&
          a.drone_ha === b.drone_ha &&
          a.active === b.active
        )
          return;
        if (a.drone_ha !== b.drone_ha) methodChanges.push(b.code + ': drone ' + a.drone_ha + '->' + b.drone_ha + ' ha');
        b.updated_at = nowIso_();
        dbUpdate_(SHEETS.FIELDS, a._row, b);
        if (a.active && !b.active) retirePlanBlocks_(a.field_id, 'Voided'); // the same as removing it
        changed++;
      });
      audit_(c.user.username, 'FIELDS_SAVE', 'field', divisionId, {
        rows: rows.length,
        changed: changed,
        method_changes: methodChanges.slice(0, 20)
      });
      return { changed: changed };
    });
  });
}

// ---- FoliarPlan.gs
/** The FOLIAR PLAN: what is mixed for ONE hectare.
 *
 *  The foliar is four compounds mixed with water: Zinc, Epsom salt, Wuxal and (depending on the month) Urea or T65. It is decided how many kg of each compound go on one
 *  hectare. The ACTIVE plan is simply the one that was entered LAST (no effective dates: whatever was entered last is the ratio in use, whenever it was entered). The spray
 *  entry screen multiplies it by the hectares sprayed to suggest the kg of each compound; the person can change the kg (what was really mixed is what is stored) and an
 *  event that is far from the plan is flagged. Earlier plans stay in the sheet and in the audit log (never deleted), but only the active one is shown.
 */

/** The active plans in the order they were entered, oldest first (the last one is THE active plan). */
function plansAll_() {
  return dbAll_(SHEETS.PLANS)
    .filter(function (p) {
      return p.status === 'Active';
    })
    .sort(function (a, b) {
      return a._row - b._row;
    });
}
/** The active plan: the one entered last, whatever its date (the date argument is only there for the callers that ask "on this day"). */
function planOn_(date, plans) {
  const list = plans || plansAll_();
  return list.length ? list[list.length - 1] : null;
}
/** The active plan as a list of one (or none) for the screens. */
function activePlanList_() {
  const p = planOn_(todayStr_(), plansAll_());
  return p ? [shapePlan_(p)] : [];
}
function shapePlan_(p) {
  return {
    plan_id: p.plan_id,
    effective_from: p.effective_from,
    zinc: Number(p.zinc_kg_ha) || 0,
    epsom: Number(p.epsom_kg_ha) || 0,
    wuxal: Number(p.wuxal_kg_ha) || 0,
    fourth_name: p.fourth_name,
    fourth: Number(p.fourth_kg_ha) || 0,
    note: p.note,
    set_by: p.set_by,
    set_at: p.set_at
  };
}

/** The Foliar planning screen: the active plan (the one entered last). */
function api_listPlans(token) {
  return wrap_(function () {
    authz_(token, ['foliar.plan']);
    const cur = planOn_(todayStr_(), plansAll_());
    return {
      today: todayStr_(),
      fourth_options: FOURTH_COMPOUNDS.slice(),
      current: cur ? shapePlan_(cur) : null
    };
  });
}

function api_savePlan(token, p) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.plan']);
    p = p || {};
    const eff = todayStr_(); // (only the day it was entered: nothing depends on it, the last plan entered is the active one)
    const vals = {};
    MIX_FIXED.forEach(function (m) {
      vals[m.key] = cleanNum_(p[m.key], m.name + ' (kg per ha)', { required: true, min: 0, max: 10000 });
    });
    const fourthName = String(p.fourth_name || '');
    if (FOURTH_COMPOUNDS.indexOf(fourthName) < 0) fail_('Choose the fourth compound: ' + FOURTH_COMPOUNDS.join(' or ') + '.', 'VALIDATION');
    const fourth = cleanNum_(p.fourth, fourthName + ' (kg per ha)', { required: true, min: 0, max: 10000 });
    if (!(vals.zinc + vals.epsom + vals.wuxal + fourth > 0)) fail_('Enter the kg per hectare of at least one compound.', 'VALIDATION');
    const note = cleanText_(p.note, 200, 'Note', false);
    return withLock_(function () {
      const now = nowIso_();
      const id = newId_('PLN');
      dbAppend_(SHEETS.PLANS, [
        {
          plan_id: id,
          effective_from: eff,
          zinc_kg_ha: vals.zinc,
          epsom_kg_ha: vals.epsom,
          wuxal_kg_ha: vals.wuxal,
          fourth_name: fourthName,
          fourth_kg_ha: fourth,
          note: note,
          status: 'Active',
          set_by: c.user.username,
          set_at: now
        }
      ]);
      audit_(c.user.username, 'FOLIAR_PLAN_SAVE', 'foliar_plan', id, {
        effective_from: eff,
        zinc: vals.zinc,
        epsom: vals.epsom,
        wuxal: vals.wuxal,
        fourth_name: fourthName,
        fourth: fourth
      });
      return { plan_id: id };
    });
  });
}

/** The four compounds of a spray event or line as a list [{name, kg}], or null for an older event that recorded one total kg. */
function mixOf_(r) {
  if (r.zinc_kg === '' || r.zinc_kg === undefined || r.zinc_kg === null) return null;
  return [
    { name: 'Zinc', kg: Number(r.zinc_kg) || 0 },
    { name: 'Epsom salt', kg: Number(r.epsom_kg) || 0 },
    { name: 'Wuxal', kg: Number(r.wuxal_kg) || 0 },
    { name: r.fourth_name === 'T65' ? 'T65' : 'Urea', kg: Number(r.fourth_kg) || 0 }
  ];
}

/** What to check an event's compounds against: flags (text) for every compound whose kg is further than the tolerance from plan kg/ha x ha. */
function planFlags_(plan, mix, totalHa, tolPct) {
  if (!plan) return ['NO FOLIAR PLAN ENTERED'];
  const out = [],
    tol = (Number(tolPct) || 0) / 100;
  const check = function (name, actual, perHa) {
    const want = perHa * totalHa;
    if (!(want > 0)) {
      if (actual > 0) out.push(name.toUpperCase() + ' NOT IN PLAN');
      return;
    }
    const dev = (actual - want) / want;
    if (Math.abs(dev) > tol + 1e-9) out.push(name.toUpperCase() + ' ' + (dev > 0 ? '+' : '') + Math.round(dev * 100) + '% VS PLAN');
  };
  check('Zinc', mix.zinc, Number(plan.zinc_kg_ha) || 0);
  check('Epsom salt', mix.epsom, Number(plan.epsom_kg_ha) || 0);
  check('Wuxal', mix.wuxal, Number(plan.wuxal_kg_ha) || 0);
  if (mix.fourth_name !== plan.fourth_name) {
    if (mix.fourth > 0 || Number(plan.fourth_kg_ha) > 0)
      out.push(mix.fourth_name.toUpperCase() + ' INSTEAD OF ' + String(plan.fourth_name).toUpperCase());
  } // (only the name in the list was changed, no kg either side: nothing to flag)
  else check(mix.fourth_name, mix.fourth, Number(plan.fourth_kg_ha) || 0);
  return out;
}

// ---- FoliarSchedule.gs
/** THE MONTHLY DRONE SPRAY SCHEDULE (the plan file) and its calendar of stamps.
 *
 *  The plan file (FoliarPlanData.gs, from "Foliar Plan.xlsx") says, for every field that is sprayed by drone, on which weekday, in which week of the month and in which half of the day
 *  (morning AM / evening PM) how many ha of its drone part are sprayed. It is the same every month. It is kept in the sheet FoliarTemplate.
 *  When a month is opened for the first time it is copied into the sheet FoliarStamps: one STAMP per planned block of one field's drone part. A stamp has a date and a half-day.
 *  "Week n" means the n-th occurrence of that weekday in the month (the 1st Monday, the 2nd Monday ...), so week 1 is days 1-7 of the month, week 2 is days 8-14 and so on.
 *
 *  The colour of a stamp is not stored: it is worked out from the spraying that was really recorded. The drone ha sprayed on a field part in the month are shared over that part's stamps in
 *  the order of their dates: a stamp is DONE (green) when its ha were sprayed, OVERDUE (red) when its day has passed and it is not done, otherwise PLANNED (grey; today's are DUE).
 *  People with the scheduling task drag a grey or red stamp to another day of the month (today or later) and half-day; a green stamp cannot be moved. A morning or evening block holds
 *  at most `foliar_block_max_ha` (5 ha) and a day at most `foliar_day_max_ha` (9 ha).
 *  Only drone parts are scheduled for now (no plan for the manual parts yet).
 */
const STAMP_TOL = 0.05;
const HALVES = ['AM', 'PM'];

function weekdayOf_(date) {
  const d = new Date(date + 'T00:00:00Z').getUTCDay();
  return d === 0 ? 7 : d;
} // 1 = Monday ... 7 = Sunday
function monthKey_(date) {
  return String(date).slice(0, 7);
}
function validMonth_(m) {
  return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(m));
}
function monthDays_(month) {
  return new Date(Date.UTC(+month.slice(0, 4), +month.slice(5, 7), 0)).getUTCDate();
}
function addMonths_(month, k) {
  const y = +month.slice(0, 4),
    m = +month.slice(5, 7) - 1 + k;
  return new Date(Date.UTC(y, m, 1)).toISOString().slice(0, 7);
}
/** The date of the n-th occurrence (1 = first) of a weekday in a month, or '' when the month does not have one. */
function nthWeekday_(month, weekday, n) {
  const off = (weekday - weekdayOf_(month + '-01') + 7) % 7,
    day = 1 + off + 7 * (n - 1);
  return day <= monthDays_(month) ? month + '-' + padNum_(day, 2) : '';
}
/** Short name of a division for a stamp: New Peacock -> NP. */
function divAbbr_(name) {
  const w = String(name || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  return w.length > 1
    ? w
        .map(function (x) {
          return x.charAt(0);
        })
        .join('')
        .toUpperCase()
        .slice(0, 3)
    : String(name || '')
        .slice(0, 2)
        .toUpperCase();
}

function templateAll_() {
  return dbAll_(SHEETS.TEMPLATE).filter(function (r) {
    return r.status === 'Active';
  });
}
function stampsOfMonth_(month, rows) {
  return (rows || dbAll_(SHEETS.STAMPS)).filter(function (s) {
    return s.month === month && s.status === 'Active';
  });
}

/** Make the stamps of a month from the template: every active block of the template that has no stamp yet in this month gets one (so a month is made the first time it is opened, and made
 *  again after the plan file was loaded again, which voids the old stamps and writes a new template). Only this month and the next two can be made; a month already past stays as it is.
 *  Returns true when it made some. */
function ensureMonth_(month, today, stampRows) {
  const cur = monthKey_(today);
  if (month < cur || month > addMonths_(cur, 2)) return false;
  const missingOf = function (tpl, rows) {
    const have = {};
    (rows || dbAll_(SHEETS.STAMPS)).forEach(function (s) {
      if ((s.orig_date ? monthKey_(s.orig_date) : s.month) === month) have[s.template_id] = true; // (a stamp moved into another month still covers its own slot)
    });
    return tpl.filter(function (t) {
      return !have[t.slot_id] && nthWeekday_(month, t.weekday, t.week_no);
    });
  };
  const first = templateAll_();
  if (!first.length) return false;
  if (!missingOf(first, stampRows).length) return false; // (stampRows: the rows the caller has already read, to save a read of the sheet)
  return withLock_(function () {
    const todo = missingOf(templateAll_());
    if (!todo.length) return false; // read again under the lock
    const now = nowIso_(),
      rows = [];
    todo.forEach(function (t) {
      const date = nthWeekday_(month, t.weekday, t.week_no);
      rows.push({
        stamp_id: newId_('STM'),
        month: month,
        field_id: t.field_id,
        part: t.part || 'Drone',
        ha: t.ha,
        date: date,
        half: t.half,
        orig_date: date,
        orig_half: t.half,
        template_id: t.slot_id,
        status: 'Active',
        moved_by: '',
        moved_at: '',
        created_at: now
      });
    });
    dbAppend_(SHEETS.STAMPS, rows);
    return rows.length > 0;
  });
}

/** THE MONTH A SPRAY BELONGS TO. A spray is normally counted in the month of its date. One exception (the month is a budget): when a field part was sprayed in PART in a month (some ha, but
 *  not the whole part), the ha sprayed in the next month that finish it count for the month that was unfinished (a late finish), not for the next month. A part that was not sprayed at all in
 *  a month stays unsprayed for that month, whatever happens after (the next month's spraying is the next month's), and so does one that was sprayed in full.
 *  Returns, per field, the lines {date, ha} of `month` as budgeted: the first `carryIn` ha of the month go to the month before, the first `carryOut` ha of the next month come in. */
function budgetLines_(sprayRows, idx, month, method) {
  const by = {};
  (sprayRows || []).forEach(function (l) {
    if (l.status !== 'Active' || l.method !== method) return;
    const ha = Number(l.area_ha) || 0;
    if (ha <= 0) return;
    (by[l.field_id] = by[l.field_id] || []).push({ date: l.date, ha: ha });
  });
  const raw = function (fid, m) {
    return (by[fid] || [])
      .filter(function (l) {
        return monthKey_(l.date) === m;
      })
      .sort(function (a, b) {
        return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
      });
  };
  const total = function (list) {
    return list.reduce(function (t, l) {
      return t + l.ha;
    }, 0);
  };
  const carryIn = function (fid, part, m, depth) {
    if (depth <= 0 || !(part > 0)) return 0;
    const prev = total(raw(fid, addMonths_(m, -1))) - carryIn(fid, part, addMonths_(m, -1), depth - 1);
    return prev > STAMP_TOL && prev < part - STAMP_TOL ? Math.min(total(raw(fid, m)), part - prev) : 0;
  };
  const take = function (list, ha, fromStart) {
    // the first `ha` of a month's lines (fromStart) or the rest after them
    const out = [];
    let left = ha;
    list.forEach(function (l) {
      const t = Math.min(l.ha, left);
      left -= t;
      if (fromStart ? t > 0 : l.ha - t > 1e-9) out.push({ date: l.date, ha: fromStart ? t : l.ha - t });
    });
    return out;
  };
  const out = {};
  Object.keys(by).forEach(function (fid) {
    const f = idx ? idx[fid] : null,
      part = f ? Number(method === 'Drone' ? f.drone_ha : f.manual_ha) || 0 : 0;
    const own = take(raw(fid, month), carryIn(fid, part, month, 2), false),
      next = take(raw(fid, addMonths_(month, 1)), carryIn(fid, part, addMonths_(month, 1), 2), true);
    out[fid] = own.concat(next);
  });
  return out;
}

/** The stamps of a month with their state worked out from the recorded spraying: done_ha, done_on, status ('done' | 'overdue' | 'due' | 'planned'). */
function stampStates_(month, today, stampRows, sprayRows) {
  const stamps = stampsOfMonth_(month, stampRows).map(function (s) {
    return Object.assign({}, s);
  });
  const lines = budgetLines_(sprayRows || dbAll_(SHEETS.SPRAY), fieldIndex_(), month, 'Drone'); // (a late finish in the next month counts for this month)
  const byField = groupBy_(stamps, function (s) {
    return s.field_id;
  });
  Object.keys(byField).forEach(function (fid) {
    const q = (lines[fid] || []).sort(function (a, b) {
      return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
    });
    byField[fid]
      .sort(function (a, b) {
        return a.orig_date === b.orig_date
          ? a.orig_half < b.orig_half
            ? -1
            : a.orig_half > b.orig_half
              ? 1
              : 0
          : a.orig_date < b.orig_date
            ? -1
            : 1;
      })
      .forEach(function (s) {
        let done = 0,
          last = '';
        while (s.ha - done > 1e-9 && q.length) {
          const take = Math.min(q[0].ha, s.ha - done);
          done += take;
          q[0].ha -= take;
          last = q[0].date;
          if (q[0].ha < 1e-9) q.shift();
        }
        s.done_ha = round_(done, 3);
        const complete = s.ha - done <= STAMP_TOL;
        s.done_on = complete ? last : '';
        s.state = complete ? 'done' : s.date < today ? 'overdue' : s.date === today ? 'due' : 'planned';
      });
  });
  return stamps;
}

function shapeStamp_(s, idx) {
  const f = idx[s.field_id];
  return {
    stamp_id: s.stamp_id,
    field_id: s.field_id,
    code: f ? f.code : '?',
    label: f ? fieldLabel_(f) : '?',
    division: f ? f.division : '',
    div_abbr: f ? divAbbr_(f.division) : '',
    field_ha: f ? f.area_ha : 0,
    drone_ha: f ? f.drone_ha : 0,
    part: s.part,
    ha: s.ha,
    date: s.date,
    half: s.half,
    orig_date: s.orig_date,
    orig_half: s.orig_half,
    moved: s.date !== s.orig_date || s.half !== s.orig_half,
    auto: String(s.moved_by || '').indexOf('auto:') === 0, // moved / readjusted by the SD's plan (see TomorrowPlan.gs, TomorrowSettle.gs)
    note: String(s.moved_by || '').indexOf('auto:') === 0 ? String(s.moved_by).slice(5).trim() : '',
    done_ha: s.done_ha,
    done_on: s.done_on,
    state: s.state
  };
}

/** The foliar calendar of a month: the weekday x week grid (dates), every stamp with its colour, and what the person may do. */
function api_foliarCalendar(token, month) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.calendar', 'foliar.schedule']);
    settleSafe_();
    const today = todayStr_(),
      params = getParams_(today);
    month = validMonth_(month) ? String(month) : monthKey_(today);
    const made = ensureMonth_(month, today),
      idx = fieldIndex_();
    const every = stampStates_(month, today),
      loadBlock = {},
      loadDay = {}; // what is already planned in each block and day, whoever's fields they are (the limits are for the drones)
    every.forEach(function (s) {
      loadBlock[s.date + ' ' + s.half] = round_((loadBlock[s.date + ' ' + s.half] || 0) + s.ha, 3);
      loadDay[s.date] = round_((loadDay[s.date] || 0) + s.ha, 3);
    });
    const stamps = every
      .filter(function (s) {
        return idx[s.field_id] && inScope_(c, idx[s.field_id]);
      })
      .map(function (s) {
        return shapeStamp_(s, idx);
      }); // a person sees only the stamps of their own fields
    const days = [];
    for (let n = 1; n <= 5; n++)
      for (let w = 1; w <= 7; w++) {
        const d = nthWeekday_(month, w, n);
        if (d) days.push({ date: d, weekday: w, week_no: n });
      }
    const sum = function (k) {
      return round_(
        stamps.reduce(function (t, s) {
          return t + (k === 'done' ? Math.min(s.done_ha, s.ha) : s.ha);
        }, 0),
        2
      );
    };
    return {
      month: month,
      today: today,
      can_edit: hasTask_(c, 'foliar.schedule'),
      block_max: params.foliar_block_max_ha,
      day_max: params.foliar_day_max_ha,
      days: days,
      stamps: stamps,
      load_block: loadBlock,
      load_day: loadDay,
      prev: addMonths_(month, -1),
      next: addMonths_(month, 1),
      made: made,
      has_template: templateAll_().length > 0,
      planned_ha: sum('plan'),
      done_ha: sum('done'),
      divisions: dbAll_(SHEETS.DIVISIONS)
        .filter(function (d) {
          return d.active;
        })
        .sort(function (a, b) {
          return a.seq - b.seq;
        })
        .map(function (d) {
          return { name: d.name, abbr: divAbbr_(d.name) };
        })
    };
  });
}

/** What is already planned in each block (date + half) and each day from today to the end of the plan, for everybody's fields: the limits are for the drones. */
function planLoad_(today, rows) {
  const last = planHorizon_(today),
    block = {},
    day = {};
  (rows || dbAll_(SHEETS.STAMPS)).forEach(function (s) {
    if (s.status !== 'Active' || s.date < today || s.date > last) return;
    block[s.date + ' ' + s.half] = round_((block[s.date + ' ' + s.half] || 0) + s.ha, 3);
    day[s.date] = round_((day[s.date] || 0) + s.ha, 3);
  });
  return { block: block, day: day };
}

/** May this account look at the plan of coming days on the Foliar entries? (The calendar and scheduling powers include it.) */
function foliarFutureAllowed_(c) {
  return hasTask_(c, 'foliar.future') || hasTask_(c, 'foliar.calendar') || hasTask_(c, 'foliar.schedule');
}
/** May this account move blocks on the Foliar entries? (Scheduling includes it.) */
function foliarMoveAllowed_(c) {
  return hasTask_(c, 'foliar.move') || hasTask_(c, 'foliar.schedule');
}
/** The last day that can be planned: the end of the month after next (the months that are made ahead). */
function planHorizon_(today) {
  const m = addMonths_(monthKey_(today), 2);
  return m + '-' + padNum_(monthDays_(m), 2);
}

/** Move a stamp to another day (today or later, up to the end of the month after next) and half-day, or back to the place the plan first had it. A stamp moved into another month belongs to that month from then on. Not a done stamp;
 *  not into a block or a day that would hold too much. */
function api_moveFoliarStamp(token, p) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.schedule', 'foliar.move', 'foliar.tomorrow']);
    p = p || {};
    const today = todayStr_(),
      params = getParams_(today);
    return withLock_(function () {
      const rows = dbAll_(SHEETS.STAMPS),
        cur = rows.filter(function (s) {
          return s.stamp_id === String(p.stamp_id || '') && s.status === 'Active';
        })[0];
      if (!cur) fail_('Stamp not found.', 'VALIDATION');
      const fld = fieldIndex_()[cur.field_id];
      if (!fld || !(inScope_(c, fld) || hasTask_(c, 'foliar.tomorrow'))) fail_('This field is not one of your fields.', 'FORBIDDEN'); // (tomorrow's plan is made for the whole estate)
      const date = String(p.date || ''),
        half = String(p.half || '');
      if (!isDate_(date)) fail_('Choose a day.', 'VALIDATION');
      if (HALVES.indexOf(half) < 0) fail_('Choose morning or evening.', 'VALIDATION');
      const back = date === cur.orig_date && half === cur.orig_half; // putting a block back where the plan first had it is always allowed (even if that day has passed: it is then delayed again)
      if (date < today && !back) fail_('A stamp can only be moved to today or a later day.', 'VALIDATION');
      if (date > planHorizon_(today) && !back) fail_('The plan reaches only to ' + planHorizon_(today) + '.', 'VALIDATION');
      const st = stampStates_(cur.month, today, rows).filter(function (s) {
        return s.stamp_id === cur.stamp_id;
      })[0];
      if (st.state === 'done') fail_('This stamp is green: its spraying is done and it cannot be moved.', 'VALIDATION');
      if (cur.date === date && cur.half === half) return { moved: false };
      const others = stampsOfMonth_(monthKey_(date), rows).filter(function (s) {
        return s.stamp_id !== cur.stamp_id && s.date === date;
      });
      const block = others
          .filter(function (s) {
            return s.half === half;
          })
          .reduce(function (t, s) {
            return t + s.ha;
          }, 0),
        day = others.reduce(function (t, s) {
          return t + s.ha;
        }, 0);
      if (!(back && date < today) && block + cur.ha > params.foliar_block_max_ha + 1e-9)
        fail_(
          'The ' +
            (half === 'AM' ? 'morning' : 'evening') +
            ' of ' +
            date +
            ' would hold ' +
            round_(block + cur.ha, 2) +
            ' ha; the most is ' +
            params.foliar_block_max_ha +
            ' ha.',
          'VALIDATION'
        );
      if (!(back && date < today) && day + cur.ha > params.foliar_day_max_ha + 1e-9)
        fail_(date + ' would hold ' + round_(day + cur.ha, 2) + ' ha; the most in a day is ' + params.foliar_day_max_ha + ' ha.', 'VALIDATION');
      const now = nowIso_();
      dbUpdate_(SHEETS.STAMPS, cur._row, { date: date, half: half, month: monthKey_(date), moved_by: c.user.username, moved_at: now });
      audit_(c.user.username, 'FOLIAR_STAMP_MOVE', 'foliar_stamp', cur.stamp_id, {
        field: fieldLabel_(fld),
        ha: cur.ha,
        from: cur.date + ' ' + cur.half,
        to: date + ' ' + half
      });
      return { moved: true };
    });
  });
}

/** What a person on the Foliar entries sees for a day, only on fields they may record:
 *   - the stamps planned for that day (a coming day only for an account that may look ahead);
 *   - for TODAY, for whoever may move blocks, also the planned stamps of the same weekday in the coming weeks (the edit view shows those weeks as rows);
 *   Delayed (overdue) blocks of earlier days are NOT shown: the Foliar entries lists only what the plan says is due on the day (changed 2026-12-09, a block missed five weeks running showed five times). */
function dueFor_(c, date, today, idx, sprayRows) {
  if (date > today && !foliarFutureAllowed_(c)) return [];
  const cur = monthKey_(today);
  let rows = dbAll_(SHEETS.STAMPS); // read once for every month (and the spray lines come from the caller)
  const dm = monthKey_(date);
  if (dm >= cur) {
    try {
      if (ensureMonth_(dm, today, rows)) rows = dbAll_(SHEETS.STAMPS);
    } catch (e) {
      /* the screen still works without the plan */
    }
  }
  const months = [dm],
    ahead = date === today && foliarMoveAllowed_(c); // whoever may move blocks also gets the coming weeks of this weekday (for the empty places of the edit view)
  if (date === today) {
    rows.forEach(function (s) {
      if (s.status === 'Active' && s.month < cur && months.indexOf(s.month) < 0) months.push(s.month); // earlier months that hold stamps
    });
    if (ahead)
      [1, 2].forEach(function (k) {
        const m = addMonths_(cur, k);
        if (typeof __DEVICE__ === 'undefined') {
          // (the months ahead are made on the server, when they are first looked at; a phone shows the ones it has and takes the others in with its next pull)
          try {
            if (ensureMonth_(m, today, rows)) rows = dbAll_(SHEETS.STAMPS);
          } catch (e) {
            /* the plan of that month simply is not there yet */
          }
        }
        months.push(m);
      });
  }
  const wd = weekdayOf_(today),
    last = planHorizon_(today),
    out = [];
  months.forEach(function (m) {
    stampStates_(m, today, rows, sprayRows).forEach(function (s) {
      const f = idx[s.field_id];
      if (!f || !inScope_(c, f)) return;
      const coming = ahead && s.date > today && s.date <= last && weekdayOf_(s.date) === wd;
      if (s.date === date || coming) out.push(shapeStamp_(s, idx));
    });
  });
  return out.sort(function (a, b) {
    return a.date === b.date ? (a.half < b.half ? -1 : a.half > b.half ? 1 : a.label < b.label ? -1 : 1) : a.date < b.date ? -1 : 1;
  });
}

// ------------------------------------------------------------------ the plan file: field drone ha + the template

/** Compare the plan file with the fields on the sheet. Nothing is written. */
function planFileCompare_() {
  const P = FOLIAR_PLAN_FILE,
    divs = {};
  dbAll_(SHEETS.DIVISIONS).forEach(function (d) {
    divs[String(d.name).toLowerCase()] = d;
  });
  const fidx = fieldIndex_(),
    fields = Object.keys(fidx)
      .map(function (k) {
        return fidx[k];
      })
      .filter(function (f) {
        return f.active;
      }),
    byKey = {}; // with the division name joined
  fields.forEach(function (f) {
    byKey[f.division_id + '|' + String(f.code).toUpperCase().replace(/\s+/g, '')] = f;
  });
  const find = function (abbr, code) {
    const d = divs[String(P.divisions[abbr] || '').toLowerCase()];
    return d ? byKey[d.division_id + '|' + code] : null;
  };
  const missing = [],
    problems = [],
    blocking = [],
    change = [],
    target = {};
  Object.keys(P.drone).forEach(function (k) {
    const f = find(k.slice(0, 2), k.slice(3));
    if (!f) missing.push(k);
    else target[f.field_id] = P.drone[k];
  });
  const idx = {};
  fields.forEach(function (f) {
    idx[f.field_id] = f;
  });
  fields.forEach(function (f) {
    const to = target[f.field_id] === undefined ? 0 : target[f.field_id],
      from = f.drone_ha === '' ? 0 : f.drone_ha;
    const inPlan = target[f.field_id] !== undefined;
    if (!(f.area_ha > 0)) {
      problems.push(fieldLabel_(f) + ': no area yet');
      if (inPlan) blocking.push(fieldLabel_(f) + ': no area yet');
      return;
    }
    if (to > f.area_ha + AREA_TOL) {
      const msg = fieldLabel_(f) + ': the plan has ' + to + ' ha by drone but the field area is ' + f.area_ha + ' ha';
      problems.push(msg);
      blocking.push(msg);
      return;
    }
    if (Math.abs(to - from) > 0.0005) change.push({ field_id: f.field_id, label: fieldLabel_(f), area_ha: f.area_ha, from: from, to: to });
  });
  const slots = [];
  P.slots.forEach(function (s) {
    const f = find(s.div, s.f);
    if (!f) {
      if (missing.indexOf(s.div + '/' + s.f) < 0) missing.push(s.div + '/' + s.f);
      return;
    }
    slots.push({ field_id: f.field_id, label: fieldLabel_(f), weekday: s.weekday, week_no: s.week, half: s.half, ha: s.ha });
  });
  return {
    missing: missing,
    problems: problems,
    blocking: blocking,
    change: change,
    slots: slots,
    slot_ha: round_(
      slots.reduce(function (t, s) {
        return t + s.ha;
      }, 0),
      2
    ),
    drone_fields: Object.keys(target).length,
    drone_ha_now: round_(
      fields.reduce(function (t, f) {
        return t + (f.drone_ha > 0 ? f.drone_ha : 0);
      }, 0),
      2
    ),
    drone_ha_plan: round_(
      Object.keys(target).reduce(function (t, id) {
        return t + target[id];
      }, 0),
      2
    ),
    target: target
  };
}
function planFileSummary_(r) {
  return {
    missing: r.missing,
    problems: r.problems,
    changes: r.change.map(function (x) {
      return { label: x.label, area_ha: x.area_ha, from: x.from, to: x.to };
    }),
    slot_count: r.slots.length,
    slot_ha: r.slot_ha,
    drone_fields: r.drone_fields,
    drone_ha_now: r.drone_ha_now,
    drone_ha_plan: r.drone_ha_plan
  };
}
/** Write it: the drone ha of every field (fields not in the plan: 0, so sprayed by hand), the template, and drop the stamps of this and later months so they are made again from the new template. Field areas are not touched. */
function planFileApply_(who) {
  return withLock_(function () {
    const r = planFileCompare_();
    if (r.missing.length)
      fail_('These fields of the plan file are not on the sheet (create them first): ' + r.missing.join(', ') + '.', 'VALIDATION');
    if (r.blocking.length) fail_('The plan file cannot be loaded yet: ' + r.blocking.join('; ') + '.', 'VALIDATION');
    const now = nowIso_(),
      today = todayStr_();
    const byId = {};
    dbAll_(SHEETS.FIELDS).forEach(function (f) {
      byId[f.field_id] = f;
    });
    dbUpdateMany_(
      SHEETS.FIELDS,
      r.change.map(function (x) {
        return { row: byId[x.field_id]._row, patch: { drone_ha: x.to, updated_at: now } };
      })
    );
    dbUpdateMany_(
      SHEETS.TEMPLATE,
      dbAll_(SHEETS.TEMPLATE)
        .filter(function (t) {
          return t.status === 'Active';
        })
        .map(function (t) {
          return { row: t._row, patch: { status: 'Replaced' } };
        })
    );
    dbAppend_(
      SHEETS.TEMPLATE,
      r.slots.map(function (s) {
        return {
          slot_id: newId_('TPL'),
          field_id: s.field_id,
          part: 'Drone',
          weekday: s.weekday,
          week_no: s.week_no,
          half: s.half,
          ha: s.ha,
          status: 'Active'
        };
      })
    );
    const cur = monthKey_(today),
      stale = dbAll_(SHEETS.STAMPS).filter(function (s) {
        return s.status === 'Active' && s.month >= cur && !tpSdStamp_(s) && String(s.template_id).indexOf('ADJ:') !== 0; // (the SD's own plan and its readjustments stay)
      }),
      dropped = stale.length;
    dbUpdateMany_(
      SHEETS.STAMPS,
      stale.map(function (s) {
        return { row: s._row, patch: { status: 'Voided', moved_by: 'plan reloaded' } };
      })
    );
    audit_(who, 'FOLIAR_PLAN_FILE', 'foliar_plan_file', '', {
      fields_changed: r.change.length,
      drone_ha: r.drone_ha_plan,
      slots: r.slots.length,
      stamps_dropped: dropped
    });
    return { fields_changed: r.change.length, slots: r.slots.length, slot_ha: r.slot_ha, stamps_dropped: dropped };
  });
}
function api_foliarPlanFilePreview(token) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    if (!c.isAdmin) fail_('Only the Admin can load the plan file.', 'FORBIDDEN');
    return planFileSummary_(planFileCompare_());
  });
}
function api_foliarPlanFileApply(token) {
  return wrap_(function () {
    const c = authz_(token, ['estate.manage']);
    if (!c.isAdmin) fail_('Only the Admin can load the plan file.', 'FORBIDDEN');
    return planFileApply_(c.user.username);
  });
}
/** Owner, editor: what loading the plan file would change (writes nothing). */
function previewFoliarPlanFile() {
  requireOwner_();
  const s = planFileSummary_(planFileCompare_());
  Logger.log(JSON.stringify(s, null, 1));
  return s;
}
/** Owner, editor: load the plan file (same as the Admin's button on Foliar planning). */
function loadFoliarPlanFile() {
  requireOwner_();
  const r = planFileApply_('owner');
  Logger.log(JSON.stringify(r));
  return r;
}

// ---- Home.gs
/** Where an entry stands in its round, the way the entry windows show it: the ha of the part, the running % of the round after this entry and before it (the slider),
 *  the round number and day, and whether the round was finished by this entry. */
function homeEntryRound_(partRecords, ext, resetDays, rec) {
  let out = { ext: ext, pct: 0, before: 0, round_no: 0, round_day: 1, complete: false };
  buildRounds_(partRecords, ext, resetDays).forEach(function (rd) {
    let cum = 0;
    rd.records.some(function (x) {
      if (x.record_id !== rec.record_id) {
        cum += Number(x.area_ha) || 0;
        return false;
      }
      const after = cum + (Number(x.area_ha) || 0);
      out = {
        ext: ext,
        pct: ext > 0 ? Math.min(100, round_((after / ext) * 100, 1)) : 0,
        before: ext > 0 ? Math.min(100, round_((cum / ext) * 100, 1)) : 0,
        round_no: rd.no,
        round_day: daysBetween_(rd.start, rec.date) + 1,
        complete: rd.complete && rd.end === rec.date
      };
      return true;
    });
  });
  return out;
}

/** Home: the estate at a glance, for EVERYONE who is signed in (fields and their spray method, today's plucking and spray entries and who made them).
 *  The setup checklist stays Admin-only (api_setupStatus). Read-only. */
function api_homeSummary(token) {
  return wrap_(function () {
    const c = authz_(token, null);
    const today = todayStr_(),
      names = userNames_(),
      who = function (n) {
        return names[n] || n || '';
      };
    const estate = dbAll_(SHEETS.ESTATE)[0];
    const divs = dbAll_(SHEETS.DIVISIONS)
        .filter(function (d) {
          return d.active !== false;
        })
        .sort(function (a, b) {
          return (a.seq || 0) - (b.seq || 0);
        }),
      shown = {};
    divs.forEach(function (d) {
      shown[d.division_id] = true;
    });
    const fields = fieldsAll_().filter(function (f) {
      return f.active && shown[f.division_id] && inScope_(c, f);
    }); // only the fields this person is responsible for, in the divisions that are listed (so the totals match the list)
    const divisions = divs.map(function (d) {
      return {
        division_id: d.division_id,
        name: d.name,
        fields: fields
          .filter(function (f) {
            return f.division_id === d.division_id;
          })
          .sort(function (a, b) {
            return (a.seq || 0) - (b.seq || 0);
          })
          .map(function (f) {
            return {
              field_id: f.field_id,
              code: f.code,
              name: f.name || '',
              area_ha: f.area_ha > 0 ? f.area_ha : 0,
              drone_ha: partHa_(f, 'Drone'),
              manual_ha: partHa_(f, 'Manual'),
              method: f.method || ''
            };
          })
      };
    });
    const withDrone = fields.filter(function (f) {
        return partHa_(f, 'Drone') > 0;
      }),
      withManual = fields.filter(function (f) {
        return partHa_(f, 'Manual') > 0;
      });
    const sumHa = function (l, m) {
      return round_(
        l.reduce(function (s, f) {
          return s + partHa_(f, m);
        }, 0),
        1
      );
    };
    const idx = fieldIndex_(),
      params = getParams_(today),
      hhmm = function (t) {
        return String(t || '').slice(11, 16);
      };
    const leafAll = dbAll_(SHEETS.LEAF).filter(function (r) {
        return r.status === 'Active';
      }),
      leafBy = groupBy_(leafAll, function (r) {
        return r.field_id;
      });
    const leaf = leafAll
      .filter(function (r) {
        return r.date === today && idx[r.field_id] && inScope_(c, idx[r.field_id]);
      })
      .map(function (r) {
        const f = idx[r.field_id],
          ext = partExt_(f, f.method === 'Mixed' ? r.method : f.method);
        return Object.assign(
          {
            field_id: r.field_id,
            method: r.method,
            kg: round_(Number(r.kg) || 0, 1),
            ha: round_(Number(r.area_ha) || 0, 2),
            by: who(r.entered_by),
            at: hhmm(r.entered_at)
          },
          homeEntryRound_(partRecs_(f, r.method, leafBy[r.field_id] || []), ext, resetDays_('pluck', params), r)
        );
      });
    const sprayAll = sprayLinesWithOrder_(dbAll_(SHEETS.SPRAY_EVENTS)),
      sprayBy = groupBy_(sprayAll, function (r) {
        return r.field_id;
      });
    const spray = sprayAll
      .filter(function (r) {
        return r.date === today && idx[r.field_id] && inScope_(c, idx[r.field_id]);
      })
      .map(function (r) {
        const f = idx[r.field_id],
          ext = partExt_(f, f.method === 'Mixed' ? r.method : f.method);
        return Object.assign(
          {
            field_id: r.field_id,
            method: r.method,
            ha: round_(Number(r.area_ha) || 0, 2),
            kg: round_(Number(r.kg_applied) || 0, 2),
            start: r.start_time,
            end: r.end_time,
            by: who(r.entered_by),
            at: hhmm(r.entered_at),
            event_id: r.event_id
          },
          homeEntryRound_(partRecs_(f, r.method, sprayBy[r.field_id] || []), ext, resetDays_('spray', params), r)
        );
      });
    const uniq = function (l) {
      const o = {};
      l.forEach(function (r) {
        o[r.field_id] = true;
      });
      return Object.keys(o).length;
    };
    return {
      today: today,
      estate: estate ? estate.name : '',
      stats: {
        fields: fields.length,
        ha: round_(
          fields.reduce(function (s, f) {
            return s + (f.area_ha > 0 ? f.area_ha : 0);
          }, 0),
          1
        ),
        drone: withDrone.length,
        drone_ha: sumHa(withDrone, 'Drone'),
        manual: withManual.length,
        manual_ha: sumHa(withManual, 'Manual'),
        mixed: fields.filter(function (f) {
          return f.method === 'Mixed';
        }).length,
        plucked_fields: uniq(leaf),
        ha_today: round_(
          leaf.reduce(function (s, r) {
            return s + r.ha;
          }, 0),
          2
        ),
        spray_events: Object.keys(
          spray.reduce(function (o, r) {
            o[r.event_id || r.field_id] = 1;
            return o;
          }, {})
        ).length,
        spray_fields: uniq(spray),
        spray_ha: round_(
          spray.reduce(function (s, r) {
            return s + r.ha;
          }, 0),
          1
        )
      },
      divisions: divisions,
      pluck_today: leaf,
      spray_today: spray
    };
  });
}

// ---- Kpis.gs
/** The KPI DASHBOARD (the research methodology, RESEARCH_METHODOLOGY_DRAFT.md sections 7.0 to 7.5).
 *
 *  Three measures, drone against manual, all calculated the same way: the SUM of a quantity over the records of one method in a period / the SUM of the hectares of the same records.
 *  A total over a total, never an average of averages, so a bigger week or month weighs more. A period with no records of a method is a gap (null), not 0.
 *    COST    = (application cost + foliar material cost) / ha sprayed         LKR per ha per spray round       (every spray event on the estate)
 *    LABOUR  = man hours / ha sprayed                                          man hours per ha per spray round (manual: men x hours; drone: the HELPERS x hours, the pilot is hired)
 *    YIELD   = kg of green leaf of the 1 ha plot                               kg per ha per plucking round     (the YIELD SAMPLE fields only: one field per division, its drone part and its manual part each hold a 1 ha plot that is weighed
 *              in every plucking round; see Estate.gs api_setSampleField. The weight IS kg per ha, so there is no division. A round's yield = the mean of its weighings; the dashboard shows it round by round.)
 *  The spray measures come from the daily cost model (DayCosts.gs dayCosts_, the `actual` scenario of each day), so the pay rule, the drone charge, the helper wage, the fuel and the
 *  compound prices are exactly those of the day they were incurred (dated parameters).
 *  One call returns every period size (week, month, 2 months, 3 months) and the whole period, so the screen switches between them without asking again. */

/** The man hours the estate's own norm needs to pluck one hectare once (8 men for an 8 hour day): the default of the simulator, which can change both. */
const PLUCK_NORM_MEN_PER_HA = 8;
const PLUCK_NORM_HOURS_PER_DAY = 8;

/** The yield sample fields, one per division: [{division_id, division, abbr, field_id, code, label, drone_ha, manual_ha}]. */
function kpiSamples_() {
  const idx = fieldIndex_();
  return Object.keys(idx)
    .map(function (k) {
      return idx[k];
    })
    .filter(function (f) {
      return f.sample && f.active;
    })
    .sort(function (a, b) {
      return a.division_seq - b.division_seq;
    })
    .map(function (f) {
      return {
        division_id: f.division_id,
        division: f.division,
        abbr: divAbbr_(f.division),
        field_id: f.field_id,
        code: f.code,
        label: fieldLabel_(f),
        drone_ha: round_(partHa_(f, 'Drone'), 3),
        manual_ha: round_(partHa_(f, 'Manual'), 3)
      };
    });
}

/** THE YIELD, from the sample plots. For each division's sample field and each part (Drone / Manual) the plucking records are walked in date order into ROUNDS (the same rounds as the entry
 *  screen: a part's round ends when its slider reached 100%, or is left unfinished too long). Every record that carries a weight (the kg of the 1 ha plot) belongs to its round; a round's yield
 *  is the mean of its weighings (kg per ha). A round without a weighing is not a point. Returns
 *    {divisions: [{division_id, division, abbr, field, Drone: [point], Manual: [point]}]} with point = {round, date (first weighing), start, end, kg, n}
 *    and `whole`: {Drone: {kg, n}, Manual: {kg, n}} (the mean of every weighing of that part of every sample field). A weight on a field that is no longer the sample is kept in the records but not drawn. */
function kpiYield_(today) {
  const samples = kpiSamples_(),
    reset = resetDays_('pluck'),
    byField = {};
  dbAll_(SHEETS.LEAF).forEach(function (r) {
    if (r.status !== 'Active' || !isDate_(r.date) || r.date > today) return;
    (byField[r.field_id] = byField[r.field_id] || []).push(r);
  });
  const idx = fieldIndex_();
  const whole = { Drone: { sum: 0, n: 0 }, Manual: { sum: 0, n: 0 } };
  const divisions = samples.map(function (sm) {
    const f = idx[sm.field_id],
      o = { division_id: sm.division_id, division: sm.division, abbr: sm.abbr, field_id: sm.field_id, field: sm.code, Drone: [], Manual: [] };
    METHODS.forEach(function (m) {
      const recs = (byField[f.field_id] || []).filter(function (r) {
        return r.method === m;
      });
      buildRounds_(recs, partExt_(f, m), reset).forEach(function (rd) {
        const w = rd.records.filter(function (r) {
          return Number(r.kg) > 0;
        });
        if (!w.length) return;
        const sum = w.reduce(function (t, r) {
          return t + Number(r.kg);
        }, 0);
        w.sort(function (a, b) {
          return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
        });
        o[m].push({ round: rd.no, date: w[0].date, start: rd.start, end: rd.complete ? rd.end : rd.last, complete: rd.complete, kg: round_(sum / w.length, 2), n: w.length });
        whole[m].sum += sum;
        whole[m].n += w.length;
      });
    });
    return o;
  });
  const mean = function (x) {
    return x.n > 0 ? { kg: round_(x.sum / x.n, 2), n: x.n } : { kg: null, n: 0 };
  };
  return { divisions: divisions, whole: { Drone: mean(whole.Drone), Manual: mean(whole.Manual) } };
}

/** The first day of the period that holds `date` for a period size. Weeks run Monday to Sunday; months are calendar months; "2 months" and "3 months" are blocks of calendar months counted from `anchor` (the first month with data). */
function kpiBucket_(size, date, anchor) {
  if (size === 'week') {
    const dow = (new Date(date + 'T00:00:00Z').getUTCDay() + 6) % 7;
    const from = addDays_(date, -dow);
    return { from: from, to: addDays_(from, 6) };
  }
  const n = size === 'm2' ? 2 : size === 'm3' ? 3 : 1;
  const ym = function (d) {
    return Number(d.slice(0, 4)) * 12 + Number(d.slice(5, 7)) - 1;
  };
  const start = ym(anchor) + Math.floor((ym(date) - ym(anchor)) / n) * n;
  const first = function (m) {
    return Math.floor(m / 12) + '-' + String((m % 12) + 1).padStart(2, '0') + '-01';
  };
  return { from: first(start), to: addDays_(first(start + n), -1) };
}

/** An empty sums record for one method in one period. */
function kpiBlank_() {
  return {
    spray_ha: 0,
    events: 0,
    days: 0,
    app: 0,
    mat: 0,
    mh: 0,
    estimated: false // a drone day that used the usual helpers or km (the officer did not say)
  };
}
/** The measures of a sums record (null where there is nothing to divide by). */
function kpiMeasures_(s) {
  const per = function (a, b) {
    return b > 0 ? round_(a / b, 2) : null;
  };
  return {
    spray_ha: round_(s.spray_ha, 3),
    events: s.events,
    days: s.days,
    estimated: s.estimated,
    cost: per(s.app + s.mat, s.spray_ha),
    app: per(s.app, s.spray_ha),
    mat: per(s.mat, s.spray_ha),
    mh: per(s.mh, s.spray_ha),
    man_hours: round_(s.mh, 2),
    total_cost: round_(s.app + s.mat, 2)
  };
}

/** The dashboard: every KPI of both methods for the whole period and for each period size. q = {} (no input). */
function api_kpis(token) {
  return wrap_(function () {
    authz_(token, ['monitor.daily']);
    const today = todayStr_();
    const rawEvents = dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
      return e.status === 'Active' && isDate_(e.date) && e.date <= today;
    });
    // THE DAYS THE MANUAL CREW SPRAYED DRONE FIELDS (the drone could not spray): the cost, the labour and the hectares of such a day are left out of the spray measures of BOTH methods
    // (all three together, so a per-ha figure stays a true total over a total); the plucking of the day stays, and the yield can be read with or without those days.
    const releasedDays = {};
    rawEvents.forEach(function (e) {
      if (isByManual_(e)) releasedDays[e.date] = true;
    });
    const events = costEvents_(rawEvents);
    // ---- one record per day and method, with its sums
    const days = {}; // date -> {Drone: sums, Manual: sums}
    const get = function (date) {
      return days[date] || (days[date] = { Drone: kpiBlank_(), Manual: kpiBlank_() });
    };
    const notes = [];
    const mdays = manualDays_(
      events.filter(function (e) {
        return !releasedDays[e.date];
      })
    ); // (such a day also does not lend its men and hours to the days that look back for a usual figure)
    const dates = [];
    events.forEach(function (e) {
      if (dates.indexOf(e.date) < 0) dates.push(e.date);
    });
    dates.sort();
    dates.forEach(function (d) {
      if (releasedDays[d]) return; // a day the manual crew sprayed drone fields: left out of the spray measures (see above)
      const dc = dayCosts_(d, events, mdays),
        a = dc.scenarios[0],
        f = dc.facts,
        row = get(d);
      dc.warnings.forEach(function (w) {
        if (notes.indexOf(w) < 0) notes.push(w);
      });
      const appOf = function (m) {
        return a.parts
          .filter(function (x) {
            return x.method === m;
          })
          .reduce(function (t, x) {
            return t + x.amount;
          }, 0);
      };
      if (f.manual_ha > 0) {
        const s = row.Manual;
        s.spray_ha += f.manual_ha;
        s.events += f.manual_events;
        s.days++;
        s.app += appOf('Manual');
        s.mat += f.material_manual;
        s.mh += a.manual_hours || 0;
      }
      if (f.drone_ha > 0) {
        const s = row.Drone;
        s.spray_ha += f.drone_ha;
        s.events += f.drone_events;
        s.days++;
        s.app += appOf('Drone');
        s.mat += f.material_drone;
        s.mh += a.helper_hours || 0;
        if (dc.drone_day && (dc.drone_day.km_estimated || dc.drone_day.workers_estimated)) s.estimated = true;
      }
    });
    // ---- add the days into periods
    const all = Object.keys(days).sort();
    const add = function (into, from) {
      into.spray_ha += from.spray_ha;
      into.events += from.events;
      into.days += from.days;
      into.app += from.app;
      into.mat += from.mat;
      into.mh += from.mh;
      into.estimated = into.estimated || from.estimated;
    };
    const whole = { Drone: kpiBlank_(), Manual: kpiBlank_() };
    all.forEach(function (d) {
      add(whole.Drone, days[d].Drone);
      add(whole.Manual, days[d].Manual);
    });
    const releasedList = Object.keys(releasedDays).sort();
    const first = all[0] || today;
    const grains = {};
    ['week', 'month', 'm2', 'm3'].forEach(function (size) {
      // every period from the first one with data to the one that holds today (a period with no records is a gap, not a missing point)
      const list = [],
        byFrom = {};
      let cur = kpiBucket_(size, first, first);
      const last = kpiBucket_(size, today, first);
      let guard = 0;
      while (cur.from <= last.from && guard++ < 400) {
        const b = { from: cur.from, to: cur.to > today ? today : cur.to, partial: cur.to > today, Drone: kpiBlank_(), Manual: kpiBlank_() };
        byFrom[cur.from] = b;
        list.push(b);
        cur = kpiBucket_(size, addDays_(cur.to, 1), first);
      }
      all.forEach(function (d) {
        const b = byFrom[kpiBucket_(size, d, first).from];
        add(b.Drone, days[d].Drone);
        add(b.Manual, days[d].Manual);
      });
      grains[size] = list.map(function (b) {
        return {
          from: b.from,
          to: b.to,
          partial: b.partial,
          drone: kpiMeasures_(b.Drone),
          manual: kpiMeasures_(b.Manual),
          released_days: releasedList.filter(function (d) {
            return d >= b.from && d <= b.to;
          }).length
        };
      });
    });

    const yld = kpiYield_(today);
    const p = getParams_(today);
    const leafPrice = (Number(p.mt_outturn) || 0) * (Number(p.nsa_per_kg) || 0);
    return {
      today: today,
      from: all[0] || null,
      to: all.length ? all[all.length - 1] : null,
      released_days: releasedList, // the days the manual crew sprayed drone fields: their cost, labour and hectares are left out
      samples: kpiSamples_(), // the yield sample fields (one per division)
      yield: yld,
      whole: {
        drone: Object.assign(kpiMeasures_(whole.Drone), { yield_kg: yld.whole.Drone.kg, yield_n: yld.whole.Drone.n }), // the yield of the simulator: the mean weighing of the sample plots
        manual: Object.assign(kpiMeasures_(whole.Manual), { yield_kg: yld.whole.Manual.kg, yield_n: yld.whole.Manual.n })
      },
      grains: grains,
      sim: {
        leaf_price: round_(leafPrice, 2),
        pluck_men_per_ha: PLUCK_NORM_MEN_PER_HA,
        pluck_hours_per_day: PLUCK_NORM_HOURS_PER_DAY,
        spray_rounds_per_month: 1,
        pluck_rounds_per_month: 4
      },
      notes: notes
    };
  });
}

// ---- Monitoring.gs
/** Shared helpers of the monitoring screens: the COST RATES in force on a day
 *  (used by the daily model, the data checker and the setup checks). The Operation details screen is in DayCosts.gs. The old Operation monitoring (rounds timeline) and Experiment
 *  monitoring (charts) screens were removed on 2026-12-06 at the user's request. */

/** username -> the person's name, for the current username and every earlier one (entries keep the username of the day they were made). */
function userNames_() {
  const m = {},
    users = dbAll_(SHEETS.USERS);
  users.forEach(function (u) {
    userPrevNames_(u).forEach(function (n) {
      m[n] = u.display_name || u.username;
    });
  });
  users.forEach(function (u) {
    m[u.username] = u.display_name || u.username;
  });
  return m;
}

/** (strict = no nearest-entry fallback: a day with no entry in force gets the default 0, which is what the data check reports.) The cost rates the Admin entered (Parameters: the drone, manual and foliar material cost groups), as a function of the date: each rate is the one in force on that day (dated parameters). */
function costRates_(strict) {
  const rows = dbAll_(SHEETS.PARAMS);
  let notes = null; // the day being looked up collects its own notes (a price taken from the nearest entry)
  const pick = function (key, date) {
    const mine = rows.filter(function (r) {
      return r.key === key;
    });
    const best = paramPick_(mine, date);
    const def = paramDef_(key);
    if (best) return parseParam_(def, best.value);
    // no entry in force that day (before the first one, or in a gap): the nearest entry is used and the day says so, instead of pricing the material at 0
    if (!strict && mine.length && def && def.dated) {
      const near = nearestParamRow_(mine, date);
      if (notes && COST_RATE_KEYS.indexOf(key) < 0) notes.push('"' + def.label + '" has no entry for ' + date + '; the nearest entry (' + near.value + ', from ' + near.effective_from + ') is used (Parameters, ' + def.group + ').');
      return parseParam_(def, near.value);
    }
    return def.def;
  };
  const memo = {}; // a day's rates are looked up once
  return function (date) {
    if (memo[date]) return memo[date];
    notes = [];
    const out = (memo[date] = {
        drone_ha: Number(pick('drone_rate_per_ha', date)) || 0,
        // the manual pay rule of that day (daily wage, norm area, overtime block)
        mp: {
          cm_wage_day: Number(pick('cm_wage_day', date)) || 0,
          cm_norm_ha: Number(pick('cm_norm_ha', date)) || 0,
          cm_extra_block_ha: Number(pick('cm_extra_block_ha', date)) || 0,
          cm_extra_block_pay: Number(pick('cm_extra_block_pay', date)) || 0
        },
        // green leaf is valued at the made tea outturn x the NSA (kg of made tea per kg of leaf x LKR per kg of made tea)
        gl: (Number(pick('mt_outturn', date)) || 0) * (Number(pick('nsa_per_kg', date)) || 0),
        compound: Object.keys(COMPOUND_PRICE_KEY).reduce(function (o, name) {
          o[name] = Number(pick(COMPOUND_PRICE_KEY[name], date)) || 0;
          return o;
        }, {})
      });
    out.notes = notes;
    notes = null;
    return out;
  };
}
/** The foliar (material) cost of a spray event or of one field line: the kg of each of its four compounds x the price of that compound on the day (r = the rates of that day). An older
 *  event with one total kg (no compounds) is priced kg x the Zinc price (the product used before the four compounds were entered). */
function foliarCost_(rec, r) {
  const mix = mixOf_(rec);
  if (!mix) return (Number(rec.kg_applied) || 0) * r.compound.Zinc;
  let t = 0;
  mix.forEach(function (m) {
    t += m.kg * (r.compound[m.name] || 0);
  });
  return t;
}
/** The LABOUR cost of one spray event: manual = the pay of its crew by the manual pay rule (daily wage up to the norm area per worker, overtime beyond it, pro rata); drone = ha x the drone
 *  charge per ha. The foliar product itself is not included: that is the MATERIAL cost, kg applied x the price per kg of that day. */
function eventCost_(e, r) {
  if (e.method === 'Drone') return (Number(e.total_ha) || 0) * r.drone_ha;
  return manualPay_(Number(e.men) || 0, Number(e.total_ha) || 0, r.mp).total;
}
/** True when something that was used in this event or line has no price in force on its day (a compound with kg but no price; an older event with one total kg and no single price): its foliar cost would be short or 0. */
function foliarUnpriced_(rec, r) {
  const mix = mixOf_(rec);
  if (!mix) return (Number(rec.kg_applied) || 0) > 0 && !(r.compound.Zinc > 0);
  return mix.some(function (m) {
    return m.kg > 0 && !(r.compound[m.name] > 0);
  });
}

// ---- Params.gs
/** Admin parameters (cost rates, windows, validation limits). Rates carry an effective-from date. */

function paramDef_(key) {
  return PARAMS.filter(function (p) {
    return p.key === key;
  })[0];
}
function parseParam_(def, raw) {
  if (raw === '' || raw === null || raw === undefined) return def.def;
  if (def.type === 'number') {
    const n = Number(raw);
    return isFinite(n) ? n : def.def;
  }
  if (def.type === 'bool') return asBool_(raw);
  return String(raw);
}

/** A dated entry applies on a date from its effective_from day to its effective_to day (blank effective_to = until a later entry takes over). */
function paramRowApplies_(r, date) {
  return r.effective_from <= date && (!r.effective_to || date <= r.effective_to);
}
/** Of the entries of ONE parameter, the one in force on a date: the latest start wins; of two with the same start the one entered later. Null when none applies. */
function paramPick_(rows, date) {
  let pick = null;
  rows.forEach(function (r) {
    if (paramRowApplies_(r, date) && (!pick || r.effective_from >= pick.effective_from)) pick = r;
  });
  return pick;
}

/** All parameter values as of a date (defaults if never set). */
function getParams_(onDate) {
  onDate = onDate || todayStr_();
  const rows = dbAll_(SHEETS.PARAMS);
  const out = {};
  PARAMS.forEach(function (def) {
    const mine = rows.filter(function (r) {
      return r.key === def.key;
    });
    let pick = null;
    if (def.dated) pick = paramPick_(mine, onDate);
    else if (mine.length) pick = mine[mine.length - 1];
    out[def.key] = pick ? parseParam_(def, pick.value) : def.def;
  });
  return out;
}

function validateParamValue_(def, value) {
  if (def.type === 'number') {
    if (value === '' || value === null || value === undefined) {
      if (def.def === '') return '';
      fail_(def.label + ' is required.', 'VALIDATION');
    }
    return String(cleanNum_(value, def.label, { min: def.min, max: def.max }));
  }
  if (def.type === 'bool') return String(value === true || String(value).toLowerCase() === 'true');
  if (def.type === 'enum') {
    if (def.options.indexOf(String(value)) < 0) fail_(def.label + ' must be one of: ' + def.options.join(', ') + '.', 'VALIDATION');
    return String(value);
  }
  if (def.type === 'date') {
    if (value === '' || value === null || value === undefined) return '';
    if (!isDate_(String(value))) fail_(def.label + ' must be a date (YYYY-MM-DD).', 'VALIDATION');
    return String(value);
  }
  return cleanText_(value, 100, def.label, false);
}

function api_listParams(token) {
  return wrap_(function () {
    authz_(token, ['params.manage']);
    const rows = dbAll_(SHEETS.PARAMS);
    const today = todayStr_();
    const cur = getParams_(today);
    return PARAMS.map(function (def) {
      const mine = rows.filter(function (r) {
        return r.key === def.key;
      });
      const last = def.dated ? paramPick_(mine, today) : mine.length ? mine[mine.length - 1] : null; // the entry in force today
      return {
        key: def.key,
        label: def.label,
        group: def.group,
        type: def.type,
        unit: def.unit || '',
        options: def.options || null,
        help: def.help || '',
        dated: !!def.dated,
        min: def.min,
        value: cur[def.key],
        is_default: !last,
        effective_from: last ? last.effective_from : '',
        effective_to: last && def.dated ? last.effective_to || '' : '',
        history_count: mine.length
      };
    });
  });
}

function api_setParam(token, p) {
  return wrap_(function () {
    const c = authz_(token, ['params.manage']);
    p = p || {};
    const def = paramDef_(p.key);
    if (!def) fail_('Unknown parameter.', 'VALIDATION');
    const value = validateParamValue_(def, p.value);
    let eff = '1900-01-01';
    if (def.dated) {
      eff = String(p.effective_from || todayStr_());
      if (!isDate_(eff)) fail_('Effective-from must be a date (YYYY-MM-DD).', 'VALIDATION');
    }
    let to = '';
    if (def.dated && p.effective_to) {
      to = String(p.effective_to);
      if (!isDate_(to)) fail_('Effective-upto must be a date (YYYY-MM-DD).', 'VALIDATION');
      if (to < eff) fail_('Effective-upto cannot be before effective-from.', 'VALIDATION');
    }
    const note = cleanText_(p.note, 200, 'Note', false);
    return withLock_(function () {
      const rows = dbAll_(SHEETS.PARAMS).filter(function (r) {
        return r.key === def.key;
      });
      const before = rows.length ? rows[rows.length - 1].value : '(default)';
      dbAppend_(SHEETS.PARAMS, [
        {
          param_id: newId_('PRM'),
          key: def.key,
          value: value,
          effective_from: eff,
          note: note,
          set_by: c.user.username,
          set_at: nowIso_(),
          effective_to: to
        }
      ]);
      audit_(c.user.username, 'PARAM_SET', 'parameter', def.key, { from: before, to: value, effective_from: eff, effective_to: to });
      return true;
    });
  });
}

function api_paramHistory(token, key) {
  return wrap_(function () {
    authz_(token, ['params.manage']);
    if (!paramDef_(key)) fail_('Unknown parameter.', 'VALIDATION');
    return dbAll_(SHEETS.PARAMS)
      .filter(function (r) {
        return r.key === key;
      })
      .sort(function (a, b) {
        return a.effective_from < b.effective_from ? 1 : a.effective_from > b.effective_from ? -1 : a.set_at < b.set_at ? 1 : -1;
      })
      .map(function (r) {
        return {
          param_id: r.param_id,
          value: r.value,
          effective_from: r.effective_from,
          effective_to: r.effective_to || '',
          note: r.note,
          set_by: r.set_by,
          set_at: r.set_at
        };
      });
  });
}

/** Remove one entry of a parameter (a wrong or out-of-date one); the days it covered then use the entry that is next in force. A new entry can be added in its place. */
function api_deleteParam(token, paramId) {
  return wrap_(function () {
    const c = authz_(token, ['params.manage']);
    return withLock_(function () {
      const row = dbAll_(SHEETS.PARAMS).filter(function (r) {
        return r.param_id === String(paramId || '');
      })[0];
      if (!row) fail_('That entry no longer exists.', 'NOT_FOUND');
      dbDeleteRow_(SHEETS.PARAMS, row._row);
      audit_(c.user.username, 'PARAM_DELETE', 'parameter', row.key, {
        value: row.value,
        effective_from: row.effective_from,
        effective_to: row.effective_to || ''
      });
      return true;
    });
  });
}

// ---- Records.gs
/** Foliar spray records and plucking records: entry (with rounds), replace on resubmit, day view, void, admin list and edit.
 *
 *  ROUNDS: for each field the records are walked in date order. The area of each record adds up; when the running total reaches the
 *  field area (within ROUND_TOL ha) the round is COMPLETE and the next record starts a new round. This gives, per field:
 *    days to complete a round = (completion date - first day of the round) + 1
 *    round gap                = first day of this round - first day of the previous round
 *  Each entry stores only that day's area; the slider in the app shows the cumulative position (earlier days frozen).
 *  A round left UNFINISHED for more than the window (spray_round_reset_days / pluck_round_reset_days: the days between two entries; Parameters) is closed as it is (expired) and the
 *  next record starts a NEW round, so the entries of one round can always be told apart. See resetDays_.
 *
 *  A field sprayed partly by drone and partly by hand (class Mixed) is plucked in TWO PARTS, entered side by side: the part sprayed by drone and
 *  the part sprayed by hand. Each part has its own record (the record's method is Drone or Manual), its own kg and its own area, and cannot
 *  exceed its part of the field. Each part has its OWN ROUNDS (the drone part may be on round 3 while the manual part is on round 2). A field with
 *  one method has one record per day and one set of rounds, as before.
 */

const AREA_TOL = 0.006; // rounding slack when comparing areas (ha)
const ROUND_TOL = 0.05; // a round counts as complete when this close to the whole field (ha)

function lockCheck_(date, params) {
  const lk = params.lock_before_date;
  if (lk && date <= lk) fail_('Records dated on or before ' + lk + ' are locked.', 'LOCKED');
}
/** People enter data for TODAY only. Entries made offline may still upload for sync_grace_days afterwards. */
function entryDateCheck_(date, params) {
  if (!isDate_(date)) fail_('Choose a valid date.', 'VALIDATION');
  const today = todayStr_();
  if (date > today) fail_('The date cannot be in the future.', 'VALIDATION');
  lockCheck_(date, params);
  if (date < addDays_(today, -params.sync_grace_days)) fail_('Past days are view only. Data can only be entered or changed for today.', 'VALIDATION');
}
function recSheet_(type) {
  return type === 'spray' ? SHEETS.SPRAY : type === 'pluck' ? SHEETS.LEAF : '';
}
function entryTask_(type) {
  return type === 'spray' ? 'foliar.manual' : 'pluck.entry'; // (a spray record belongs to an event: only the Records screen of the Admin reaches it)
}
function typeOrFail_(type) {
  if (!recSheet_(type)) fail_('Invalid record type.', 'VALIDATION');
  return type;
}

/** A field this person may record on: in scope, active and fully set up. */
function usableField_(c, f) {
  return !!f && fieldComplete_(f) && inScope_(c, f);
}
function fieldOrFail_(c, idx, id) {
  const f = idx[id];
  if (!f || !f.active) fail_('A selected field was not found.', 'VALIDATION');
  if (!inScope_(c, f)) fail_('Field ' + fieldLabel_(f) + ' is not one of your fields.', 'FORBIDDEN');
  if (!fieldComplete_(f))
    fail_('Field ' + fieldLabel_(f) + ' is not fully set up yet (area, last prune date, tea type and drone area). Ask the Admin.', 'VALIDATION');
  return f;
}

// ---------------------------------------------------------------- rounds
/** How many days a round may wait unfinished before the next record starts a new round (the settings spray_round_reset_days and pluck_round_reset_days). */
function resetDays_(type, params) {
  params = params || getParams_(todayStr_());
  return type === 'spray' ? params.spray_round_reset_days : params.pluck_round_reset_days;
}
/** resetDays: a record more than that many days after the last record of an unfinished round starts a new round; the unfinished one stays as it was (expired). */
function buildRounds_(recs, fieldHa, resetDays) {
  const list = recs.slice().sort(function (a, b) {
    return a.date < b.date
      ? -1
      : a.date > b.date
        ? 1
        : (a._rank || 0) !== (b._rank || 0)
          ? (a._rank || 0) - (b._rank || 0)
          : a.entered_at < b.entered_at
          ? -1
          : a.entered_at > b.entered_at
            ? 1
            : (a._ord || 0) - (b._ord || 0);
  });
  const rounds = [];
  let cur = null,
    lastDone = null;
  list.forEach(function (r) {
    // A round that was closed by the ROUND_TOL (a few square metres short of the field) takes the rest of the same day: a mixed field is stored as one row PER PART, so the second part's row of
    // the same save belongs to the round the first part's row completed, not to a new round (found by tests/ops-sim.js: a phantom round of 0.05 ha made the monitor show 'plucking started today').
    if (!cur && lastDone && lastDone.end === r.date && lastDone.done_ha + r.area_ha <= fieldHa + ROUND_TOL) {
      lastDone.done_ha = round_(lastDone.done_ha + r.area_ha, 3);
      lastDone.records.push(r);
      if (lastDone.by[r.method] !== undefined) lastDone.by[r.method] = round_(lastDone.by[r.method] + r.area_ha, 3);
      return;
    }
    if (cur && resetDays > 0 && daysBetween_(cur.last, r.date) > resetDays) {
      cur.expired = true;
      cur.days = daysBetween_(cur.start, cur.last) + 1;
      rounds.push(cur);
      cur = null;
    }
    if (!cur)
      cur = {
        no: rounds.length + 1,
        start: r.date,
        end: '',
        done_ha: 0,
        by: { Drone: 0, Manual: 0 },
        days: 1,
        complete: false,
        expired: false,
        records: [],
        last: r.date
      };
    cur.done_ha = round_(cur.done_ha + r.area_ha, 3);
    cur.records.push(r);
    cur.last = r.date;
    if (cur.by[r.method] !== undefined) cur.by[r.method] = round_(cur.by[r.method] + r.area_ha, 3); // foliar: how much of the round each method has covered
    if (cur.done_ha >= fieldHa - ROUND_TOL - 1e-9) {// (1e-9: 3.85 - 0.05 is 3.8000000000000003 in floating point, which put a field that is exactly 0.05 short outside the tolerance)
      cur.complete = true;
      cur.end = r.date;
      cur.days = daysBetween_(cur.start, r.date) + 1;
      rounds.push(cur);
      lastDone = cur;
      cur = null;
    }
  });
  if (cur) {
    cur.days = daysBetween_(cur.start, cur.last) + 1;
    rounds.push(cur);
  }
  return rounds;
}
/** The records of one PART of a field. A field sprayed or plucked partly by drone and partly by hand (class Mixed) has two parts, each with its OWN rounds:
 *  the drone part can be on its second round while the manual part is on its first. A field with one method has one part (all its records). */
function partRecs_(f, method, recs) {
  return f.method === 'Mixed'
    ? recs.filter(function (r) {
        return r.method === method;
      })
    : recs;
}
/** The methods that have a part on a field: [Drone], [Manual] or both. */
function partMethods_(f) {
  return f.method === 'Mixed' ? METHODS.slice() : METHODS.indexOf(f.method) >= 0 ? [f.method] : [];
}
/** The ha of a part of a field (a field with one method: the whole field). */
function partExt_(f, method) {
  return f.method === 'Mixed' ? partHa_(f, method) : f.method === method ? f.area_ha : 0;
}
/** One part's open (unfinished) round as of a date, from records dated BEFORE that date (foliar: all lines given). Its rounds are its own: a part's round
 *  is complete when its own ha are covered; after that, or after the waiting limit, the next record starts a new round. */
function partProgressAt_(recs, f, method, date, resetDays) {
  const ext = partExt_(f, method),
    rounds = buildRounds_(partRecs_(f, method, recs), ext, resetDays),
    last = rounds[rounds.length - 1];
  const stale = !!last && !last.complete && resetDays > 0 && daysBetween_(last.last, date) > resetDays; // left unfinished too long: the card starts again
  const open = last && !last.complete && !last.expired && !stale ? last : null;
  const prev = open ? rounds[rounds.length - 2] : last,
    done = open ? Math.min(open.done_ha, ext) : 0;
  return {
    ext: ext,
    done: done,
    remaining: Math.max(ext - done, 0),
    done_pct: ext > 0 ? (done / ext) * 100 : 0,
    round: open ? open.no : rounds.length + 1,
    started: open ? open.start : '',
    last: open ? open.last : '', // the day of the latest entry of the open round (when the part was last worked on)
    day_no: open ? daysBetween_(open.start, date) + 1 : 1,
    prev_start: prev ? prev.start : '',
    prev_end: prev && prev.complete ? prev.end : '',
    done_today: !!last && last.complete && last.end === date
  };
}
/** The open round(s) of a field as of a date: `parts` has one entry per method that has a part; the rest is a summary of the whole field (for a field
 *  with one method it is that part). */
function progressAt_(recs, f, date, resetDays) {
  const parts = {};
  let done = 0,
    round = 1,
    started = '',
    prevStart = '',
    prevEnd = '',
    lastDay = '';
  const ms = partMethods_(f);
  ms.forEach(function (m) {
    parts[m] = partProgressAt_(recs, f, m, date, resetDays);
  });
  ms.forEach(function (m, i) {
    const pp = parts[m];
    done += pp.done;
    if (pp.last && pp.last > lastDay) lastDay = pp.last;
    if (pp.round > round) round = pp.round;
    if (pp.started && (!started || pp.started < started)) started = pp.started;
    if (i === 0) {
      prevStart = pp.prev_start;
      prevEnd = pp.prev_end;
    }
  });
  return {
    round: round,
    done_ha: round_(done, 2),
    done_exact: done,
    parts: parts,
    remaining_ha: round_(Math.max(f.area_ha - done, 0), 2),
    done_pct: f.area_ha ? round_((done / f.area_ha) * 100, 1) : 0,
    started: started,
    last: lastDay,
    day_no: started ? daysBetween_(started, date) + 1 : 1,
    prev_start: prevStart,
    prev_end: prevEnd
  };
}
/** Area a line adds today. "complete" (the 100% button) means: everything left in the round. */
function areaFor_(line, f, doneBefore, label) {
  const remaining = round_(Math.max(f.area_ha - doneBefore, 0), 3);
  if (remaining <= 0) fail_('This round is already complete.', 'VALIDATION');
  if (line.complete === true || line.complete === 'true') return remaining;
  const area = cleanNum_(line.area_ha, label, { required: true, gt: 0 });
  if (area > remaining + AREA_TOL)
    fail_(label + ' (' + area + ' ha) is more than the area left in this round (' + round_(remaining, 2) + ' ha).', 'VALIDATION');
  return Math.min(area, remaining);
}
function recordsBefore_(type, date) {
  const m = {};
  dbAll_(recSheet_(type)).forEach(function (r) {
    if (r.status === 'Active' && r.date < date) (m[r.field_id] = m[r.field_id] || []).push(r);
  });
  return m;
}

/** Problems found when a field's records (spray lines or plucking records) are replayed in order. Returns {key: message}; a problem that already existed before a change is not new. */
function replayProblems_(type, recs, idx, fieldIds) {
  const out = {},
    by = groupBy_(recs, function (r) {
      return r.field_id;
    }),
    reset = resetDays_(type),
    spray = type === 'spray';
  fieldIds.forEach(function (fid) {
    const f = idx[fid];
    if (!f) return;
    const label = fieldLabel_(f);
    partMethods_(f).forEach(function (m) {
      const ext = partExt_(f, m),
        rounds = buildRounds_(partRecs_(f, m, by[fid] || []), ext, reset);
      rounds.forEach(function (rd, i) {
        const over = rd.done_ha - ext;
        if (over > ROUND_TOL)
          out[fid + ':cap:' + m + ':' + rd.start] =
            label +
            ': with this change the ' +
            (spray ? 'spray events' : 'plucking records') +
            ' after it would cover ' +
            round_(over, 2) +
            ' ha more than the ' +
            m.toLowerCase() +
            ' part of the field. Lower the ' +
            (spray ? 'coverage' : 'area') +
            ' here, or change the later ' +
            (spray ? 'event' : 'record') +
            ' first.';
        if (i > 0 && rounds[i - 1].complete && rd.start <= rounds[i - 1].end)
          out[fid + ':twice:' + m + ':' + rd.start] =
            label +
            ': with this change the ' +
            m.toLowerCase() +
            ' part would be finished and then ' +
            (spray ? 'sprayed' : 'plucked') +
            ' again on the same day. Change the later ' +
            (spray ? 'event' : 'record') +
            ' as well.';
      });
    });
  });
  return out;
}
/** Refuse a change (records before -> records after) that makes a field's records impossible; problems that were already there are not blamed on it. */
function checkReplay_(type, before, after, idx, fieldIds) {
  const had = replayProblems_(type, before, idx, fieldIds),
    now = replayProblems_(type, after, idx, fieldIds);
  const fresh = Object.keys(now).filter(function (k) {
    return !had[k];
  });
  if (fresh.length) fail_(now[fresh[0]], 'VALIDATION');
}

// ---------------------------------------------------------------- field pickers (what the person sees)
function api_entryFields(token, type, date) {
  return wrap_(function () {
    typeOrFail_(type);
    const c = authz_(token, [entryTask_(type)]);
    if (!isDate_(date)) fail_('Choose a valid date.', 'VALIDATION');
    const idx = fieldIndex_(),
      reset = resetDays_(type);
    const rows = dbAll_(recSheet_(type)).filter(function (r) {
      return r.status === 'Active';
    });
    const done = {},
      last = {},
      before = {};
    rows.forEach(function (r) {
      if (r.date === date) done[r.field_id] = true;
      if (r.date <= date && (!last[r.field_id] || r.date > last[r.field_id])) last[r.field_id] = r.date;
      if (r.date < date) (before[r.field_id] = before[r.field_id] || []).push(r);
    });
    const out = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .filter(function (f) {
        return usableField_(c, f);
      })
      .sort(function (a, b) {
        return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
      })
      .map(function (f) {
        const p = progressAt_(before[f.field_id] || [], f, date, reset),
          parts = type === 'pluck' ? partsOf_(f, p) : undefined;
        delete p.done_exact;
        delete p.parts;
        return {
          field_id: f.field_id,
          code: f.code,
          name: f.name,
          division: f.division,
          area_ha: f.area_ha,
          method: f.method,
          drone_ha: f.drone_ha,
          manual_ha: f.manual_ha,
          parts: parts,
          tea_type: f.tea_type,
          sample: type === 'pluck' && !!f.sample, // the yield sample field of its division: its plucking also takes the weight of the 1 ha plot of each part
          recorded: !!done[f.field_id],
          last_date: last[f.field_id] || '',
          progress: p
        };
      });
    return { fields: out, plan: type === 'pluck' ? pluckPlanOf_(c, date) : null, today: todayStr_(), editable_from: addDays_(todayStr_(), -getParams_(todayStr_()).sync_grace_days) };
  });
}

/** THE SD'S PLUCKING PLAN OF A DAY, as the plucking sheet needs it: `on` when the SD saved plucking for that day (then the sheet starts from the planned fields, an AFO can add others with the plus
 *  button), and the planned ha per field. null for the Admin (the Admin sees every field). Nothing is ever refused here: plucking records are not limited by the plan. */
function pluckPlanOf_(c, date) {
  if (c.isAdmin) return null;
  const out = { on: false, fields: {} };
  dbAll_(SHEETS.PLUCK_PLAN).forEach(function (m) {
    const ha = Number(m.ha) || 0;
    if (m.status !== 'Active' || m.date !== date || ha <= 0) return;
    out.on = true;
    out.fields[m.field_id] = round_((out.fields[m.field_id] || 0) + ha, 2);
  });
  return out;
}

// ---------------------------------------------------------------- saving (new entry, or REPLACE the record for that field and day)
/** One plucking line of a part of a field. The area is always entered (the slider). The GREEN LEAF WEIGHT is entered only on the yield sample field of a division (`sample` true), and then it is the
 *  weight of the 1 ha plot of that part, i.e. kg per ha for this plucking round; it may be left out. On any other field a weight is not kept (an older phone that still sends one is not refused). */
function pluckLine_(line, f, params, doneBefore, sample) {
  let kg = '';
  const raw = line.kg;
  if (sample && raw !== undefined && raw !== null && String(raw).trim() !== '') kg = round_(cleanNum_(raw, 'Green leaf weight of the 1 ha plot', { gt: 0, max: 1000000 }), 3);
  const area = areaFor_(line, f, doneBefore, 'Plucked area');
  const flags = [];
  const mx = params.leaf_kg_per_ha_max;
  if (kg !== '' && mx !== '' && mx !== undefined && kg > mx) flags.push('KG/HA HIGH (' + round_(kg, 1) + ')');
  return { kg: kg, area_ha: round_(area, 3), flags: flags.join('; ') };
}

/** The lines of one field in an entry: one for a field with one method; for a Mixed field a `parts` list, one item per part (Drone / Manual). */
function plotItems_(line, f) {
  if (f.method !== 'Mixed') return [{ part: f.method, line: line, key: f.field_id }];
  const parts = Array.isArray(line.parts) ? line.parts : [];
  if (!parts.length) fail_('This field is sprayed partly by drone and partly by hand: enter its drone part and its manual part.', 'VALIDATION');
  return parts.map(function (pt) {
    if (!pt || METHODS.indexOf(pt.part) < 0 || partHa_(f, pt.part) <= 0)
      fail_('This field has no ' + String(pt && pt.part).toLowerCase() + ' part.', 'VALIDATION');
    return { part: pt.part, line: pt, key: f.field_id + '|' + pt.part };
  });
}
/** The key a stored record has within its field: a Mixed field has one record per part. */
function recKey_(f, r) {
  return f && f.method === 'Mixed' ? r.field_id + '|' + r.method : r.field_id;
}

function savePluckLines_(c, p) {
  p = p || {};
  let lines = Array.isArray(p.lines) ? p.lines : [];
  if (!lines.length) fail_('Select at least one field.', 'VALIDATION');
  if (lines.length > 100) fail_('Too many fields in one entry.', 'VALIDATION');
  // a field listed twice (the same tap sent twice) is ONE line: the last one stands
  const lastOf = {};
  lines.forEach(function (l, i) {
    if (l && l.field_id) lastOf[l.field_id] = i;
  });
  lines = lines.filter(function (l, i) {
    return !(l && l.field_id) || lastOf[l.field_id] === i;
  });
  const sheet = recSheet_('pluck');
  return withLock_(function () {
    const params = getParams_(todayStr_());
    entryDateCheck_(p.date, params);
    const idx = fieldIndex_();
    const existing = {},
      before = {},
      active = dbAll_(sheet).filter(function (r) {
        return r.status === 'Active';
      });
    active.forEach(function (r) {
      if (r.date === p.date) existing[recKey_(idx[r.field_id], r)] = r;
      else if (r.date < p.date) (before[r.field_id] = before[r.field_id] || []).push(r);
    });
    const seen = {},
      touched = {},
      inserts = [],
      updates = [],
      warnings = [],
      now = nowIso_();
    lines.forEach(function (line) {
      const f = fieldOrFail_(c, idx, line.field_id);
      let part = '';
      touched[f.field_id] = true;
      try {
        const prog = progressAt_(before[f.field_id] || [], f, p.date, resetDays_('pluck', params));
        plotItems_(line, f).forEach(function (it) {
          part = f.method === 'Mixed' ? ' (' + it.part.toLowerCase() + ' part)' : '';
          if (seen[it.key]) fail_('appears twice in this entry.', 'VALIDATION');
          seen[it.key] = true;
          const pp = partProgress_(f, it.part, prog),
            ext = pp.ext,
            doneBefore = pp.done;
          const vals = pluckLine_(it.line, { area_ha: ext }, params, doneBefore, !!f.sample);
          const prev = existing[it.key];
          if (prev) updates.push({ prev: prev, vals: vals, f: f });
          else
            inserts.push(
              Object.assign(
                {
                  record_id: newId_('PLK'),
                  date: p.date,
                  field_id: f.field_id,
                  method: it.part,
                  prune_date: f.last_prune_date,
                  status: 'Active',
                  entered_by: c.user.username,
                  entered_at: now
                },
                vals
              )
            );
          if (vals.flags) warnings.push(fieldLabel_(f) + part + ': ' + vals.flags);
        });
      } catch (e) {
        if (e instanceof AppError) throw new AppError('Field ' + fieldLabel_(f) + part + ': ' + e.message, e.code);
        throw e;
      }
    });
    // a day saved late (or saved again) must not make the days AFTER it impossible
    const newVals = {};
    updates.forEach(function (u) {
      newVals[u.prev.record_id] = u.vals;
    });
    checkReplay_(
      'pluck',
      active,
      active
        .map(function (r) {
          return newVals[r.record_id] ? Object.assign({}, r, newVals[r.record_id]) : r;
        })
        .concat(inserts),
      idx,
      Object.keys(touched)
    );
    updates.forEach(function (u) {
      const was = { kg: u.prev.kg, area: u.prev.area_ha };
      dbUpdate_(sheet, u.prev._row, Object.assign({}, u.vals, { edited_by: c.user.username, edited_at: now }));
      audit_(c.user.username, 'RECORD_REPLACE', 'pluck', u.prev.record_id, {
        date: p.date,
        field: u.f.code,
        part: u.prev.method,
        before: was,
        after: u.vals
      });
    });
    dbAppend_(sheet, inserts);
    audit_(c.user.username, 'PLUCK_SAVE', 'pluck', '', { date: p.date, new: inserts.length, replaced: updates.length });
    return { saved: inserts.length + updates.length, replaced: updates.length, warnings: warnings };
  });
}

function api_savePluck(token, p) {
  return wrap_(function () {
    return savePluckLines_(authz_(token, ['pluck.entry']), p);
  });
}

// ---------------------------------------------------------------- day view, void, admin list/edit
function canVoid_(c, r, f, params, today) {
  if (r.status !== 'Active') return false;
  if (params.lock_before_date && r.date <= params.lock_before_date) return false;
  if (hasTask_(c, 'records.manage')) return f ? inScope_(c, f) : c.isAdmin; // (the Records power only reaches the fields this account may see)
  if (r.start_time !== undefined) return false; // spray lines belong to an event: delete the event from the Foliar spray tab
  if (!hasTask_(c, entryTask_('pluck')) || !f || !inScope_(c, f) || !ownsName_(c.user, r.entered_by)) return false;
  return r.date >= addDays_(today, -params.sync_grace_days) && daysBetween_(String(r.entered_at).slice(0, 10), today) <= params.edit_window_days;
}

function shapeRecord_(type, r, idx, c, params, today) {
  const f = idx[r.field_id];
  const o = {
    record_id: r.record_id,
    date: r.date,
    field_id: r.field_id,
    field_code: f ? f.code : '?',
    field_name: f ? f.name : '',
    division: f ? f.division : '',
    method: r.method,
    status: r.status,
    void_reason: r.void_reason,
    flags: r.flags,
    entered_by: r.entered_by,
    entered_at: r.entered_at,
    edited_by: r.edited_by,
    edited_at: r.edited_at,
    area_ha: r.area_ha
  };
  if (type === 'spray') {
    o.start_time = r.start_time;
    o.end_time = r.end_time;
    o.hours = r.hours;
    o.units = r.units;
    o.event_id = r.event_id;
    o.kg_applied = r.kg_applied;
    o.pct_total = r.pct_total;
  } else {
    o.kg = r.kg > 0 ? r.kg : ''; // the weight of the 1 ha plot (yield sample fields only): kg per ha for this plucking round
    o.kg_per_ha = r.kg > 0 ? round_(r.kg, 1) : '';
    o.sample = !!(f && f.sample);
  }
  o.field_area_ha = f ? f.area_ha : '';
  o.can_void = canVoid_(c, r, f, params, today);
  o.can_edit =
    type === 'pluck' && r.status === 'Active' && hasTask_(c, 'records.manage') && !(params.lock_before_date && r.date <= params.lock_before_date);
  return o;
}

/** Records for one date on the fields this person may see, with the round each one belongs to. */
function api_dayRecords(token, type, date) {
  return wrap_(function () {
    typeOrFail_(type);
    const c = authz_(token, [entryTask_(type)]);
    if (!isDate_(date)) fail_('Choose a valid date.', 'VALIDATION');
    const idx = fieldIndex_(),
      params = getParams_(todayStr_()),
      today = todayStr_();
    const all = dbAll_(recSheet_(type)).filter(function (r) {
      return r.status === 'Active';
    });
    const day = all.filter(function (r) {
      return r.date === date && idx[r.field_id] && inScope_(c, idx[r.field_id]);
    });
    const byField = {};
    all.forEach(function (r) {
      (byField[r.field_id] = byField[r.field_id] || []).push(r);
    });
    const roundsOf = {};
    return day.map(function (r) {
      const o = shapeRecord_(type, r, idx, c, params, today);
      const f = idx[r.field_id],
        rk = recKey_(f, r);
      const rounds =
        roundsOf[rk] ||
        (roundsOf[rk] = buildRounds_(
          partRecs_(f, r.method, byField[r.field_id]),
          partExt_(f, f.method === 'Mixed' ? r.method : f.method),
          resetDays_(type, params)
        ));
      rounds.forEach(function (rd) {
        if (
          rd.records.some(function (x) {
            return x.record_id === r.record_id;
          })
        )
          o.round = { no: rd.no, day: daysBetween_(rd.start, r.date) + 1, complete: rd.complete && rd.end === r.date, start: rd.start };
      });
      return o;
    });
  });
}

function api_listRecords(token, q) {
  return wrap_(function () {
    const c = authz_(token, ['records.manage']);
    q = q || {};
    const type = q.type === 'pluck' ? 'pluck' : 'spray';
    const params = getParams_(todayStr_()),
      today = todayStr_(),
      idx = fieldIndex_();
    let rows = dbAll_(recSheet_(type)).filter(function (r) {
      const f = idx[r.field_id];
      return f ? inScope_(c, f) : c.isAdmin;
    });
    if (q.from && isDate_(q.from))
      rows = rows.filter(function (r) {
        return r.date >= q.from;
      });
    if (q.to && isDate_(q.to))
      rows = rows.filter(function (r) {
        return r.date <= q.to;
      });
    if (q.field_id)
      rows = rows.filter(function (r) {
        return r.field_id === q.field_id;
      });
    if (FIELD_METHODS.indexOf(q.method) >= 0)
      rows = rows.filter(function (r) {
        return r.method === q.method;
      });
    if (q.status === 'Active' || q.status === 'Voided')
      rows = rows.filter(function (r) {
        return r.status === q.status;
      });
    rows.sort(function (a, b) {
      return a.date === b.date ? (a.entered_at < b.entered_at ? 1 : -1) : a.date < b.date ? 1 : -1;
    });
    return {
      total: rows.length,
      rows: rows.slice(0, 500).map(function (r) {
        return shapeRecord_(type, r, idx, c, params, today);
      })
    };
  });
}

function findRecord_(type, id) {
  const rec = dbAll_(recSheet_(typeOrFail_(type))).filter(function (r) {
    return r.record_id === id;
  })[0];
  if (!rec) fail_('Record not found.', 'VALIDATION');
  return rec;
}

function api_voidRecord(token, type, id, reason) {
  return wrap_(function () {
    const c = authz_(token, null);
    typeOrFail_(type);
    const why = cleanText_(reason, 200, 'Reason', true);
    if (why.length < 3) fail_('Please give a reason.', 'VALIDATION');
    return withLock_(function () {
      const params = getParams_(todayStr_());
      const rec = findRecord_(type, id);
      if (type === 'spray' && rec.event_id) {
        // a spray record is one field of an event: the whole event goes
        if (!hasTask_(c, 'records.manage')) fail_('Delete spray events from the Foliar spray tab.', 'FORBIDDEN');
        return deleteEvent_(c, rec.event_id, why, true);
      }
      const idx = fieldIndex_();
      if (!canVoid_(c, rec, idx[rec.field_id], params, todayStr_()))
        fail_('You cannot void this record (not yours, past days are view only, locked, or already voided).', 'FORBIDDEN');
      if (type === 'pluck') {
        const active = dbAll_(recSheet_('pluck')).filter(function (r) {
          return r.status === 'Active';
        });
        checkReplay_(
          'pluck',
          active,
          active.filter(function (r) {
            return r.record_id !== id;
          }),
          idx,
          [rec.field_id]
        );
      }
      dbUpdate_(recSheet_(type), rec._row, { status: 'Voided', void_reason: why, edited_by: c.user.username, edited_at: nowIso_() });
      audit_(c.user.username, 'RECORD_VOID', type, id, { reason: why, date: rec.date });
      return true;
    });
  });
}

/** Admin edit of the measurements (not date or field: void and re-enter for those). */
function api_editRecord(token, type, id, patch) {
  return wrap_(function () {
    const c = authz_(token, ['records.manage']);
    typeOrFail_(type);
    patch = patch || {};
    if (type === 'spray')
      fail_(
        'A spray record is one field of a spray event. Open the event on the Foliar spray tab to change it, or void the event here and enter it again.',
        'VALIDATION'
      );
    return withLock_(function () {
      const params = getParams_(todayStr_());
      const rec = findRecord_(type, id);
      if (rec.status !== 'Active') fail_('Voided records cannot be edited.', 'VALIDATION');
      lockCheck_(rec.date, params);
      const f = fieldIndex_()[rec.field_id];
      if (!f) fail_('Field not found.', 'VALIDATION');
      if (!inScope_(c, f)) fail_('This record is on a field that is not yours.', 'FORBIDDEN');
      const prog = progressAt_(recordsBefore_(type, rec.date)[rec.field_id] || [], f, rec.date, resetDays_(type, params)),
        part = f.method === 'Mixed' && METHODS.indexOf(rec.method) >= 0 ? rec.method : f.method,
        pp = partProgress_(f, part, prog);
      const fieldLike = { method: rec.method, area_ha: pp.ext };
      const doneBefore = pp.done;
      const before = { kg: rec.kg, area: rec.area_ha };
      const upd = pluckLine_({ kg: patch.kg, area_ha: patch.area_ha }, fieldLike, params, doneBefore, !!f.sample);
      upd.edited_by = c.user.username;
      upd.edited_at = nowIso_();
      const active = dbAll_(recSheet_(type)).filter(function (r) {
        return r.status === 'Active';
      });
      checkReplay_(
        type,
        active,
        active.map(function (r) {
          return r.record_id === id ? Object.assign({}, r, upd) : r;
        }),
        fieldIndex_(),
        [rec.field_id]
      );
      dbUpdate_(recSheet_(type), rec._row, upd);
      audit_(c.user.username, 'RECORD_EDIT', type, id, { before: before, after: upd });
      return true;
    });
  });
}

// ---- SprayEvents.gs
/** Foliar spray EVENTS.
 *
 *  Workers know how much foliar they MIXED and which fields they sprayed, not the kg per field. So foliar is recorded per event:
 *    SprayEvents   one row per event: kg applied, men, drones (Drone only), start and end time, total ha covered.
 *    SprayRecords  one row per field covered by the event (same event_id): the ha sprayed by THIS event, the cumulative % of the field
 *                  reached (pct_total), and that field's share of the event's kg and hours (shared out by hectares).
 *  A field's coverage adds up over events (and days) within a round, exactly like plucking: a round is complete when the whole field (for a
 *  Mixed field: the method's part) is covered (see Records.gs). The slider in the app shows the cumulative %, and its minimum is what earlier events
 *  already covered.
 *  An event is one method only (all Drone or all Manual).
 *  The foliar is a mix of four compounds (Zinc, Epsom salt, Wuxal and Urea or T65, see FoliarPlan.gs): an event stores the kg of each (kg_applied is their sum), and each field line its share
 *  of each, by hectares. An older event (before this) has one total kg and no compounds; it is still read and priced at the Zinc price.
 *  A round left unfinished for more than the window (Parameters: spray_round_reset_days) is closed as it is and the next
 *  spray event on that part starts a NEW round, so the card in the app starts again from 0% and the events of one round can always be told apart.
 *
 *  A field can be sprayed partly by drone and partly by hand (Fields.drone_ha; the rest is manual). Each method covers only ITS part of the
 *  field: in a Drone event the coverage % is a % of the field's drone part, in a Manual event a % of its manual part. The two parts have SEPARATE
 *  rounds: the drone part can be on its second round while the manual part is on its first. A part that was finished today cannot be sprayed again
 *  today; on a later day it starts a new round.
 *
 *  ANY event of a day can be changed or deleted, not only the last one. Each event stores the hectares it covered; a field's running
 *  % is worked out by replaying its events in order. So after a change the field's events are replayed and the change is refused only if
 *  that would leave the field in an impossible state (a later event then covers more than a method's part, or the field is finished and
 *  sprayed again on the same day). The stored running % of every later event is then recalculated. Deleting marks the event and its
 *  lines Voided (audit kept).
 */

const MIN_LINE_HA = 0.005;
/** The task that records spray events: the Foliar entries (the old Foliar spray screen, spray.entry, was merged into it on 2026-12-06). */
const SPRAY_ENTRY_TASKS = ['foliar.drone', 'foliar.manual'];
/** The blocks of the Drone sheet, in the order of the day. An event of a block sorts after the older events of its day (rank 0) and Morning before Evening, whatever the order they were saved in. */
const BLOCKS = ['Morning', 'Evening'];
/** DRONE FIELDS SPRAYED BY THE MANUAL CREW. When the drone cannot spray (rain, a fault) the pilot, the SD or the Admin RELEASES drone fields (FieldRelease.gs) and the field officer enters the
 *  spraying of the DRONE part of those fields with the manual crew (men, hours). Such an event is stored as an ordinary event of the DRONE part (method Drone, so the rounds, the field's drone progress,
 *  the foliar calendar and the plan checks work as they always did) and carries the mark below in its `flags` (and in the flags of its lines): no new column, so no sheet or phone layout changes.
 *  Everything that is ABOUT THE CREW AND THE COST (day cost, labour, the experiment results) reads such an event as a MANUAL one (costEvents_); the screens show it as a manual entry. */
const MANUAL_CREW_FLAG = 'MANUAL CREW';
function isByManual_(x) {
  return !!x && String(x.flags || '').indexOf(MANUAL_CREW_FLAG) >= 0 && x.method === 'Drone';
}
/** The method an event is SHOWN and costed as: Manual for a drone part sprayed by the manual crew. */
function shownMethod_(e) {
  return isByManual_(e) ? 'Manual' : e.method;
}
/** The events as the cost model sees them: an event of the drone part sprayed by the manual crew is a Manual event (its men, hours and ha), never a Drone one (no drone, helper or fuel cost). */
function costEvents_(events) {
  return events.map(function (e) {
    return isByManual_(e) ? Object.assign({}, e, { method: 'Manual', drones: 0, helpers: '', km: '' }) : e;
  });
}
/** The place of an event in its day: the pilot's sheet blocks first (Morning, Evening), then the manual crew's entries on released drone fields (the drone did not spray after the release). */
function eventRank_(e) {
  return isByManual_(e) ? BLOCKS.length + 1 : blockRank_(e.block);
}
function blockRank_(b) {
  return BLOCKS.indexOf(b) + 1;
}
function ordKey_(date, row, rank) {
  return date + '#' + (rank || 0) + '#' + ('0000000' + row).slice(-7);
}
function evKey_(e) {
  return ordKey_(e.date, e._row, eventRank_(e));
}

/** Active spray lines, each tagged with the creation order of its event. Lines from before events existed come first on their day. */
function sprayLinesWithOrder_(events) {
  const rowOf = {},
    rankOf = {};
  events.forEach(function (e) {
    rowOf[e.event_id] = e._row;
    rankOf[e.event_id] = eventRank_(e);
  });
  return dbAll_(SHEETS.SPRAY)
    .filter(function (r) {
      return r.status === 'Active';
    })
    .map(function (r) {
      r._ord = r.event_id ? rowOf[r.event_id] || 0 : 0;
      r._rank = r.event_id ? rankOf[r.event_id] || 0 : 0;
      r._key = ordKey_(r.date, r._ord, r._rank);
      return r;
    });
}
function groupBy_(list, keyFn) {
  const m = {};
  list.forEach(function (x) {
    const k = keyFn(x);
    (m[k] = m[k] || []).push(x);
  });
  return m;
}

/** After a change: the stored running % (pct_total) of every active line of these fields, worked out again by replaying them. pct_total is the % of the
 *  METHOD'S PART of the field covered so far in that part's round (for a field with one method: of the whole field). */
function recomputePct_(fieldIds, idx) {
  const events = dbAll_(SHEETS.SPRAY_EVENTS),
    by = groupBy_(sprayLinesWithOrder_(events), function (l) {
      return l.field_id;
    }),
    reset = resetDays_('spray');
  fieldIds.forEach(function (fid) {
    const f = idx[fid];
    if (!f || !(f.area_ha > 0)) return;
    partMethods_(f).forEach(function (m) {
      const ext = partExt_(f, m);
      if (!(ext > 0)) return;
      buildRounds_(partRecs_(f, m, by[fid] || []), ext, reset).forEach(function (rd) {
        let cum = 0;
        rd.records.forEach(function (l) {
          cum = round_(cum + l.area_ha, 3);
          const pct = rd.complete && ext - cum <= ROUND_TOL + 1e-9 ? 100 : round_((cum / ext) * 100, 1);
          if (l.pct_total !== pct) dbUpdate_(SHEETS.SPRAY, l._row, { pct_total: pct });
        });
      });
    });
  });
}
/** One method's part of a field in its open round: ha of the part, ha done, ha left, % done, its round number. prog comes from progressAt_. */
function partProgress_(f, method, prog) {
  const pp = prog && prog.parts && prog.parts[method];
  if (pp) return pp;
  return {
    ext: partExt_(f, method),
    done: 0,
    remaining: partExt_(f, method),
    done_pct: 0,
    round: 1,
    started: '',
    last: '',
    day_no: 1,
    prev_start: '',
    prev_end: '',
    done_today: false
  };
}
/** For the app: each method's part of a field and how much of it is done in ITS open round (prog from progressAt_). `done` = the part was finished today. */
function partsOf_(f, prog) {
  const parts = {};
  METHODS.forEach(function (m) {
    const pp = partProgress_(f, m, prog);
    parts[m] = {
      ha: round_(pp.ext, 3),
      done_ha: round_(pp.done, 3),
      remaining_ha: round_(pp.remaining, 3),
      done_pct: round_(pp.done_pct, 1),
      done: pp.ext > 0 && !!pp.done_today,
      round: pp.round,
      started: pp.started,
      last: pp.last || '',
      day_no: pp.day_no
    };
  });
  return parts;
}
/** The methods this person may record: Drone with the Drone spray sheet task (the pilot), Manual with the Manual spray events task (the SD); the Admin both. */
function allowedMethods_(c) {
  if (c.isAdmin) return METHODS.slice();
  return METHODS.filter(function (m) {
    return hasTask_(c, m === 'Drone' ? 'foliar.drone' : 'foliar.manual');
  });
}

function shapeEvent_(e, lines, no, c, idx, byField, params, today) {
  const inScopeAll =
    lines.length > 0 &&
    lines.every(function (l) {
      return idx[l.field_id] && inScope_(c, idx[l.field_id]);
    });
  const visible = lines.some(function (l) {
    return idx[l.field_id] && inScope_(c, idx[l.field_id]);
  });
  if (!visible) return null;
  const key = evKey_(e);
  const outLines = lines.map(function (l) {
    const f = idx[l.field_id];
    if (!f || !inScope_(c, f))
      return {
        field_id: '',
        code: '',
        label: 'Another field',
        division: '',
        field_ha: 0,
        part_ha: 0,
        mixed: false,
        area_ha: l.area_ha,
        pct_total: l.pct_total,
        pct_method: 0,
        before_pct: 0,
        max_pct: 0,
        kg: l.kg_applied,
        mix: mixOf_(l),
        hidden: true
      }; // not one of this person's fields (or a field this phone does not hold): no name, no code
    const others = (byField[l.field_id] || []).filter(function (x) {
      return x.event_id !== e.event_id;
    });
    const pp = f
      ? partProgress_(
          f,
          e.method,
          progressAt_(
            others.filter(function (x) {
              return x._key < key;
            }),
            f,
            e.date,
            params.spray_round_reset_days
          )
        )
      : { ext: 0, done: 0 };
    const after = pp.ext > 0 ? (pp.ext - pp.done - l.area_ha <= ROUND_TOL + 1e-9 ? 100 : round_(((pp.done + l.area_ha) / pp.ext) * 100, 1)) : 0;
    // later events of the same method in the same round already use part of the method's part: this line cannot be raised past what is left
    let laterHa = 0;
    if (f)
      buildRounds_(partRecs_(f, e.method, byField[l.field_id] || []), pp.ext, params.spray_round_reset_days).forEach(function (rd) {
        if (
          rd.records.some(function (x) {
            return x.event_id === e.event_id;
          })
        )
          rd.records.forEach(function (x) {
            if (x._key > key && x.method === e.method) laterHa += x.area_ha;
          });
      });
    const maxPct = pp.ext > 0 ? Math.max(0, Math.min(100, Math.floor(((pp.ext - laterHa) / pp.ext) * 100 + 1e-9))) : 0;
    return {
      field_id: l.field_id,
      code: f ? f.code : '?',
      label: f ? fieldLabel_(f) : '?',
      division: f ? f.division : '',
      field_ha: f ? f.area_ha : 0,
      part_ha: pp.ext,
      mixed: !!f && f.method === 'Mixed',
      area_ha: l.area_ha,
      pct_total: l.pct_total,
      pct_method: after,
      before_pct: pp.ext > 0 ? round_((pp.done / pp.ext) * 100, 1) : 0,
      max_pct: maxPct,
      kg: l.kg_applied,
      mix: mixOf_(l)
    };
  });
  const dateOk = !(params.lock_before_date && e.date <= params.lock_before_date) && e.date >= addDays_(today, -params.sync_grace_days);
  let reason = '';
  if (!dateOk) reason = 'Past days are view only.';
  else if (!inScopeAll) reason = 'It includes fields that are not yours.';
  else if (allowedMethods_(c).indexOf(shownMethod_(e)) < 0) reason = 'Your job role does not record this kind of spray event.';
  return {
    event_id: e.event_id,
    date: e.date,
    no: no,
    method: shownMethod_(e), // (a drone part sprayed by the manual crew is a Manual entry on every screen)
    by_manual: isByManual_(e),
    kg: e.kg_applied,
    men: e.men,
    drones: e.drones,
    helpers: e.helpers === undefined ? '' : e.helpers,
    km: e.km === undefined ? '' : e.km,
    block: e.block || '',
    start_time: e.start_time,
    end_time: e.end_time,
    hours: e.hours,
    total_ha: e.total_ha,
    kg_per_ha: e.total_ha > 0 ? round_(e.kg_applied / e.total_ha, 2) : '',
    mix: mixOf_(e),
    plan_id: e.plan_id,
    flags: e.flags,
    entered_by: e.entered_by,
    entered_at: e.entered_at,
    edited_by: e.edited_by,
    lines: outLines,
    can_edit: !reason,
    can_delete: !reason,
    lock_reason: reason
  };
}

/** What the Foliar entries needs for one day: the person's fields (with how much of the current round is already sprayed) and the day's events. */
function api_sprayDay(token, date) {
  return wrap_(function () {
    const c = authz_(token, SPRAY_ENTRY_TASKS);
    if (!isDate_(date)) fail_('Choose a valid date.', 'VALIDATION');
    const today = todayStr_(),
      params = getParams_(today),
      idx = fieldIndex_();
    const events = dbAll_(SHEETS.SPRAY_EVENTS).filter(function (e) {
      return e.status === 'Active';
    });
    const lines = sprayLinesWithOrder_(events),
      byField = groupBy_(lines, function (l) {
        return l.field_id;
      }),
      byEvent = groupBy_(
        lines.filter(function (l) {
          return l.event_id;
        }),
        function (l) {
          return l.event_id;
        }
      );
    const fields = Object.keys(idx)
      .map(function (k) {
        return idx[k];
      })
      .filter(function (f) {
        return usableField_(c, f);
      })
      .sort(function (a, b) {
        return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
      })
      .map(function (f) {
        const mine = (byField[f.field_id] || []).filter(function (x) {
            return x.date <= date;
          }),
          p = progressAt_(mine, f, date, params.spray_round_reset_days); // events after the chosen day do not count
        let lastDate = '';
        mine.forEach(function (x) {
          if (x.date > lastDate) lastDate = x.date;
        });
        const parts = partsOf_(f, p);
        return {
          field_id: f.field_id,
          code: f.code,
          name: f.name,
          division: f.division,
          area_ha: f.area_ha,
          method: f.method,
          drone_ha: f.drone_ha,
          manual_ha: f.manual_ha,
          parts: parts,
          tea_type: f.tea_type,
          last_date: lastDate,
          done_today: f.method !== 'Mixed' && !!parts[f.method] && parts[f.method].done,
          progress: { round: p.round, done_ha: p.done_ha, done_pct: p.done_pct, remaining_ha: p.remaining_ha, started: p.started, last: p.last, day_no: p.day_no }
        };
      });
    const day = events
      .filter(function (e) {
        return e.date === date;
      })
      .sort(function (a, b) {
        return a._row - b._row;
      });
    const out = [];
    day.forEach(function (e) {
      const o = shapeEvent_(e, byEvent[e.event_id] || [], out.length + 1, c, idx, byField, params, today); // numbered among the events this person sees (a phone holds no other)
      if (o) out.push(o);
    });
    return {
      fields: fields,
      events: out,
      methods: allowedMethods_(c),
      today: today,
      editable_from: addDays_(today, -params.sync_grace_days),
      plans: activePlanList_(), // [the active plan] (the one entered last), or []
      fourth_options: FOURTH_COMPOUNDS.slice(),
      tolerance_pct: params.foliar_plan_tolerance_pct,
      due: dueFor_(c, date, today, idx, lines),
      can_move: foliarMoveAllowed_(c), // may drag a delayed or planned block to another day on this screen
      can_future: foliarFutureAllowed_(c), // may choose a coming day
      horizon_to: planHorizon_(today),
      day_max_ha: params.foliar_day_max_ha,
      block_max_ha: params.foliar_block_max_ha,
      plan_load: planLoad_(today), // what is already planned in each block and day (for the places a block can be moved to)
      plan_gate: sprayPlanGate_(c, date) // the SD's saved plan as a restriction for this day (null for the Admin): per method the planned fields, their ha and what is already entered
    };
  });
}

function api_saveSprayEvent(token, ev) {
  return wrap_(function () {
    // The Drone spray sheet (api_saveDroneSheet) is how the pilot enters drone spraying. This door still takes ONE event of either method (the SD's manual events, and an event made the old way), each for the method the account's tasks allow.
    const c = authz_(token, SPRAY_ENTRY_TASKS);
    return withLock_(function () {
      return saveEvent_(c, ev || {});
    });
  });
}

/** The kg of the four compounds of an event: Zinc, Epsom salt, Wuxal and the fourth (Urea or T65). All four must be given (0 when a compound was not used) and the total must be above 0.
 *  A phone from before the compounds existed sends one total kg: that is accepted as it is (legacy: true) and the event then has no compounds. */
function parseMix_(ev) {
  const keys = ['zinc_kg', 'epsom_kg', 'wuxal_kg', 'fourth_kg', 'fourth_name'],
    any = keys.some(function (k) {
      return ev[k] !== undefined && ev[k] !== null && ev[k] !== '';
    });
  if (!any) {
    const kg = cleanNum_(ev.kg, 'Foliar applied (kg)', { required: true, gt: 0, max: 100000 });
    return { legacy: true, total: kg };
  }
  const mix = { legacy: false };
  MIX_FIXED.forEach(function (m) {
    mix[m.key] = cleanNum_(ev[m.key + '_kg'], m.name + ' (kg)', { required: true, min: 0, max: 100000 });
  });
  mix.fourth_name = String(ev.fourth_name || '');
  if (FOURTH_COMPOUNDS.indexOf(mix.fourth_name) < 0) fail_('Choose the fourth compound: ' + FOURTH_COMPOUNDS.join(' or ') + '.', 'VALIDATION');
  mix.fourth = cleanNum_(ev.fourth_kg, mix.fourth_name + ' (kg)', { required: true, min: 0, max: 100000 });
  mix.total = round_(mix.zinc + mix.epsom + mix.wuxal + mix.fourth, 3);
  if (!(mix.total > 0)) fail_('Enter the kg of the compounds that were mixed: the total must be more than 0.', 'VALIDATION');
  if (mix.total > 100000) fail_('The total kg is too high.', 'VALIDATION');
  return mix;
}

const ALL_PCT = 99.95; // a coverage of this % or more means the whole part
const NOTHING_LEFT_HA = 0.0005; // less than this is left of a part: there is nothing to spray
const PER_HR_MAX_PARAM = { Drone: 'drone_ha_per_hr_max', Manual: 'manual_ha_per_hr_max' };

/** The fields of an event: each once, each one this person may record on, with the coverage asked for (the % of the part reached by this event). */
function eventFields_(c, ev, idx) {
  const raw = Array.isArray(ev.lines) ? ev.lines : [];
  if (!raw.length) fail_('Select at least one field.', 'VALIDATION');
  if (raw.length > 100) fail_('Too many fields in one event.', 'VALIDATION');
  // a field listed twice (the same tap sent twice, or the line added again) is ONE line: the last one stands
  const byId = {},
    order = [];
  raw.forEach(function (l) {
    l = l || {};
    const f = fieldOrFail_(c, idx, l.field_id);
    if (!byId[f.field_id]) order.push(f.field_id);
    byId[f.field_id] = { f: f, pct: l.pct };
  });
  return order.map(function (id) {
    return byId[id];
  });
}

/** How it was sprayed: the phone sends it; an older phone did not, and then only a field with one method tells. */
/** Does the event say its drone part was sprayed by the manual crew? Only an account that records manual spraying may say it. */
function eventByManual_(c, ev) {
  if (!(ev.by_manual === true || ev.by_manual === 'true' || ev.by_manual === 1)) return false;
  if (!hasTask_(c, 'foliar.manual')) fail_('Your job role does not record manual spraying.', 'FORBIDDEN');
  return true;
}
function eventMethod_(c, ev, fl) {
  let method = String(ev.method || '');
  if (!method) {
    const kinds = {};
    fl.forEach(function (x) {
      kinds[x.f.method] = true;
    });
    method = kinds.Drone && !kinds.Manual && !kinds.Mixed ? 'Drone' : kinds.Manual && !kinds.Drone && !kinds.Mixed ? 'Manual' : '';
    if (kinds.Drone && kinds.Manual) fail_('One spray event can only include fields of one method (all Drone or all Manual).', 'VALIDATION');
  }
  if (METHODS.indexOf(method) < 0) fail_('Choose how the foliar was sprayed: Drone or Manual.', 'VALIDATION');
  if (allowedMethods_(c).indexOf(method) < 0) fail_('Your job role does not record this kind of spray event.', 'FORBIDDEN');
  return method;
}

/** The crew and the time of an event. A Drone event has one man per drone, and may say how many EPP helpers went with the drone and how many km our vehicle drove
 *  (blank = not told: the Daily comparison then uses the usual values). */
function eventCrew_(ev, method) {
  const drones = method === 'Drone' ? cleanNum_(ev.drones, 'Number of drones', { required: true, min: 1, max: 50, int: true }) : 0;
  const men = method === 'Drone' ? drones : cleanNum_(ev.men, 'Number of men', { required: true, min: 1, max: 500, int: true });
  const blank = function (v) {
    return v === '' || v === null || v === undefined;
  };
  const helpers = method === 'Drone' && !blank(ev.helpers) ? cleanNum_(ev.helpers, 'EPP helpers', { min: 0, max: 20, int: true }) : '';
  const km = method === 'Drone' && !blank(ev.km) ? cleanNum_(ev.km, 'Distance driven (km)', { min: 0, max: 2000 }) : '';
  if (!isTime_(ev.start_time) || !isTime_(ev.end_time)) fail_('Enter the start and end time.', 'VALIDATION');
  const minutes = minutes_(ev.end_time) - minutes_(ev.start_time);
  if (minutes <= 0) fail_('End time must be after start time.', 'VALIDATION');
  return { drones: drones, men: men, hours: round_(minutes / 60, 3), helpers: helpers, km: km };
}

/** The event being changed (null for a new one), when this person may change it. */
function existingEvent_(c, ev, id, events) {
  const existing = events.filter(function (e) {
    return e.event_id === id;
  })[0];
  if (!existing) return null;
  if (existing.status !== 'Active') fail_('This spray event was deleted.', 'VALIDATION');
  if (existing.date !== ev.date) fail_('The date of a spray event cannot be changed.', 'VALIDATION');
  if (allowedMethods_(c).indexOf(shownMethod_(existing)) < 0) fail_('Your job role does not record this kind of spray event.', 'FORBIDDEN');
  return existing;
}

/** The event this one repeats: the same day, the same method and the same fields, each with the coverage this event asks for (the % of the part reached). The same thing sent again (a second tap, a phone
 *  that sent it again, the same entry made again) is not a new event: it takes the place of the earlier one, so nothing is refused and nothing is counted twice. A later pass over a field with a
 *  higher coverage is a different event and is left alone. Events of the Drone / Manual sheet are not looked at (the sheet of a day already replaces its own events). Null when there is none. */
function repeatedEventOf_(c, ev) {
  if (!isDate_(String(ev.date || ''))) return null;
  let fl, method, byManual;
  try {
    fl = eventFields_(c, ev, fieldIndex_());
    byManual = eventByManual_(c, ev);
    method = byManual ? 'Drone' : eventMethod_(c, ev, fl);
  } catch (e) {
    return null; // the usual checks report what is wrong with it
  }
  const all = dbAll_(SHEETS.SPRAY_EVENTS);
  const id = String(ev.event_id || '');
  if (
    id &&
    all.some(function (e) {
      return e.event_id === id;
    })
  )
    return null; // it names an event: that is an edit of it, as always
  const cands = all.filter(function (e) {
    return e.status === 'Active' && e.date === ev.date && e.method === method && !e.block && isByManual_(e) === byManual;
  });
  if (!cands.length) return null;
  const lines = dbAll_(SHEETS.SPRAY).filter(function (l) {
    return l.status === 'Active' && l.event_id;
  });
  const found = cands.filter(function (e) {
    const mine = lines.filter(function (l) {
      return l.event_id === e.event_id;
    });
    if (mine.length !== fl.length) return false;
    return fl.every(function (x) {
      const l = mine.filter(function (m) {
        return m.field_id === x.f.field_id;
      })[0];
      const pct = Number(x.pct);
      if (!l || !isFinite(pct)) return false;
      const got = Number(l.pct_total);
      if (pct >= ALL_PCT) return got >= ALL_PCT - 0.1;
      // a line within ROUND_TOL ha of the whole part was stored as the whole part (lineArea_): asking for it again is the same thing
      const ext = partExt_(x.f, method);
      if (got >= ALL_PCT - 0.1 && ext > 0 && (ext * (100 - pct)) / 100 <= ROUND_TOL + 1e-9) return true;
      return Math.abs(got - pct) <= 0.2;
    });
  });
  return found.length ? found[found.length - 1] : null; // (the latest, if there were ever two)
}

/** The ha one field adds in an event, from the coverage asked for. pp = the progress of that part of the field before the event (partProgress_). */
function lineArea_(label, method, mixed, ext, pp, pctAsked) {
  const part = mixed ? 'the ' + method.toLowerCase() + ' part of this field' : 'this field';
  if (pp.done_today) fail_(label + ': ' + part + ' was already fully sprayed earlier today.', 'VALIDATION');
  if (pp.remaining <= NOTHING_LEFT_HA) fail_(label + ': there is nothing left to spray in the ' + method.toLowerCase() + ' part.', 'VALIDATION');
  const pct = cleanNum_(pctAsked, label + ' coverage', { required: true, gt: 0, max: 100 });
  const target = pct >= ALL_PCT ? ext : (ext * pct) / 100;
  let area = target - pp.done;
  if (area < MIN_LINE_HA)
    fail_(
      label +
        ': set the coverage above ' +
        Math.round(pp.done_pct) +
        '% (that much of the ' +
        method.toLowerCase() +
        ' part was already sprayed earlier in this round).',
      'VALIDATION'
    );
  area = round_(area, 3); // (what is STORED is what the round counts: the 'complete' test below must see the same figure buildRounds_ will see)
  if (pp.remaining - area <= ROUND_TOL + 1e-9) area = pp.remaining; // (inclusive, with a floating point margin: exactly 0.05 ha short counts as complete everywhere, like buildRounds_) // within a few square metres of the whole part: it is complete
  area = round_(Math.min(area, pp.remaining), 3);
  return { area: area, pct_total: round_(((pp.done + area) / pp.ext) * 100, 1) };
}

/** What is unusual about an event: flags are shown, never a reason to refuse. Returns {flags, plan} (plan = the active foliar plan, the one entered last, none for an older one-total event). */
function eventFlags_(params, method, total, hours, events, id, mix, date) {
  const flags = [],
    hi = params[PER_HR_MAX_PARAM[method]];
  if (hi !== '' && hi !== undefined && total / hours > hi) flags.push('HA/HR HIGH (' + round_(total / hours, 2) + ')');
  if (method === 'Drone') {
    // the drones cannot spray more than a day's capacity
    const dayHa =
      events
        .filter(function (e) {
          return e.status === 'Active' && e.method === 'Drone' && !isByManual_(e) && e.date === date && e.event_id !== id;
        })
        .reduce(function (t, e) {
          return t + (Number(e.total_ha) || 0);
        }, 0) + total;
    if (dayHa > params.foliar_day_max_ha + 1e-9) flags.push('DRONE DAY ' + round_(dayHa, 2) + ' HA (MORE THAN ' + params.foliar_day_max_ha + ')');
  }
  const plan = mix.legacy ? null : planOn_(date, plansAll_());
  if (!mix.legacy)
    planFlags_(plan, mix, total, params.foliar_plan_tolerance_pct).forEach(function (fl) {
      flags.push(fl);
    });
  return { flags: flags, plan: plan };
}

/** Share a total (kg, hours) over the lines by their ha: each line is rounded to 3 places and the last one takes what is left, so the lines always add up to the total. */
function shareOut_(total, areas) {
  const sum = areas.reduce(function (t, a) {
    return t + a;
  }, 0);
  let left = round_(total, 3);
  return areas.map(function (a, i) {
    const v = i === areas.length - 1 ? left : round_(total * (sum > 0 ? a / sum : 0), 3);
    left = round_(left - v, 3);
    return v;
  });
}

/** Write an event: its row, its field lines (new, changed, removed), the running % of the fields it touches, and the audit entry. */
function persistEvent_(c, s) {
  const ev = s.ev,
    mix = s.mix,
    by = c.user.username,
    now = nowIso_(),
    existing = s.existing,
    flagText = s.flags.join('; ');
  const none = function (v) {
    return mix.legacy ? '' : v;
  }; // an older one-total event has no compounds
  const evVals = {
    method: s.method,
    kg_applied: round_(mix.total, 3),
    men: s.crew.men,
    drones: s.crew.drones,
    start_time: ev.start_time,
    end_time: ev.end_time,
    hours: s.crew.hours,
    total_ha: s.total,
    flags: flagText,
    zinc_kg: none(round_(mix.zinc, 3)),
    epsom_kg: none(round_(mix.epsom, 3)),
    wuxal_kg: none(round_(mix.wuxal, 3)),
    fourth_name: none(mix.fourth_name),
    fourth_kg: none(round_(mix.fourth, 3)),
    plan_id: s.plan ? s.plan.plan_id : '',
    helpers: s.crew.helpers,
    km: s.crew.km,
    block: s.block || ''
  };
  if (existing) dbUpdate_(SHEETS.SPRAY_EVENTS, existing._row, Object.assign({}, evVals, { edited_by: by, edited_at: now }));
  else dbAppend_(SHEETS.SPRAY_EVENTS, [Object.assign({ event_id: s.id, date: ev.date, status: 'Active', entered_by: by, entered_at: now }, evVals)]);
  const areas = s.lines.map(function (l) {
    return l.area;
  });
  const kg = shareOut_(mix.total, areas),
    hours = shareOut_(s.crew.hours, areas),
    zinc = shareOut_(mix.zinc, areas),
    epsom = shareOut_(mix.epsom, areas),
    wuxal = shareOut_(mix.wuxal, areas),
    fourth = shareOut_(mix.fourth, areas);
  const inserts = [],
    kept = {};
  s.lines.forEach(function (l, i) {
    kept[l.f.field_id] = true;
    const vals = {
      method: s.method,
      start_time: ev.start_time,
      end_time: ev.end_time,
      hours: hours[i],
      units: s.method === 'Drone' && !s.byManual ? s.crew.drones : s.crew.men,
      area_ha: l.area,
      kg_applied: kg[i],
      pct_total: l.pct_total,
      flags: flagText,
      zinc_kg: none(zinc[i]),
      epsom_kg: none(epsom[i]),
      wuxal_kg: none(wuxal[i]),
      fourth_name: none(mix.fourth_name),
      fourth_kg: none(fourth[i])
    };
    if (l.old) dbUpdate_(SHEETS.SPRAY, l.old._row, Object.assign(vals, { edited_by: by, edited_at: now }));
    else
      inserts.push(
        Object.assign(
          {
            record_id: newId_('SPR'),
            date: ev.date,
            field_id: l.f.field_id,
            method: s.method,
            prune_date: l.f.last_prune_date,
            status: 'Active',
            entered_by: existing ? existing.entered_by : by,
            entered_at: existing ? existing.entered_at : now,
            event_id: s.id
          },
          vals
        )
      );
  });
  s.oldLines.forEach(function (l) {
    if (!kept[l.field_id])
      dbUpdate_(SHEETS.SPRAY, l._row, { status: 'Voided', void_reason: 'Removed from the event', edited_by: by, edited_at: now });
  });
  dbAppend_(SHEETS.SPRAY, inserts);
  recomputePct_(Object.keys(s.touched), s.idx);
  audit_(by, existing ? 'SPRAY_EVENT_EDIT' : 'SPRAY_EVENT_SAVE', 'spray_event', s.id, {
    date: ev.date,
    method: s.method,
    kg: mix.total,
    mix: mix.legacy ? undefined : [mix.zinc, mix.epsom, mix.wuxal, mix.fourth_name + ' ' + mix.fourth],
    men: s.crew.men,
    drones: s.crew.drones,
    ha: s.total,
    fields: s.lines.length,
    before: existing
      ? { kg: existing.kg_applied, men: existing.men, drones: existing.drones, ha: existing.total_ha, fields: s.oldLines.length }
      : undefined
  });
}

/** THE SD'S SAVED PLAN AS A RESTRICTION. When the SD has saved a plan for a day (Tomorrow's foliar spray), the people who enter that day's spraying may only enter the planned fields, and at most the planned
 *  hectares of a field and method over the whole day (all their entries added up). Each method is on its own: drone ha planned (stamps 'SD:<date>') restrict the drone entries, manual ha planned (ManualPlan)
 *  restrict the manual entries; a method with nothing planned stays free. Only a plan the SD saved counts (never the default calendar). The Admin is not restricted, and neither is the drone part sprayed by the
 *  manual crew (a released field: the release decides). Returns { Drone: {on, fields:{field_id:{ha, used}}}, Manual: {...} } (used = ha already entered that day), or null for the Admin. */
const PLAN_TOL_ = 0.05;
function sprayPlanGate_(c, date) {
  if (c.isAdmin) return null;
  const out = { Drone: { on: false, fields: {} }, Manual: { on: false, fields: {} } };
  dbAll_(SHEETS.STAMPS).forEach(function (s) {
    if (s.status !== 'Active' || s.date !== date || s.part !== 'Drone' || String(s.template_id || '').indexOf('SD:') !== 0) return;
    const ha = Number(s.ha) || 0;
    if (ha <= 0) return;
    const g = out.Drone;
    g.on = true;
    g.fields[s.field_id] = g.fields[s.field_id] || { ha: 0, used: 0 };
    g.fields[s.field_id].ha += ha;
  });
  dbAll_(SHEETS.MANUAL_PLAN).forEach(function (m) {
    if (m.status !== 'Active' || m.date !== date) return;
    const ha = Number(m.ha) || 0;
    if (ha <= 0) return;
    const g = out.Manual;
    g.on = true;
    g.fields[m.field_id] = g.fields[m.field_id] || { ha: 0, used: 0 };
    g.fields[m.field_id].ha += ha;
  });
  if (!out.Drone.on && !out.Manual.on) return out;
  dbAll_(SHEETS.SPRAY).forEach(function (l) {
    if (l.status !== 'Active' || l.date !== date || isByManual_(l)) return;
    const g = out[l.method === 'Manual' ? 'Manual' : 'Drone'];
    if (g.on && g.fields[l.field_id]) g.fields[l.field_id].used += Number(l.area_ha) || 0;
  });
  ['Drone', 'Manual'].forEach(function (m) {
    Object.keys(out[m].fields).forEach(function (id) {
      out[m].fields[id].ha = round_(out[m].fields[id].ha, 2);
      out[m].fields[id].used = round_(out[m].fields[id].used, 2);
    });
  });
  return out;
}
/** Estate people (assistant field officers and field officers) may add fields the SD did not plan; pilots may not. */
function isEstateRole_(c) {
  const rt = c && c.role ? String(c.role.role_type || '') : '';
  return rt === 'fo' || rt === 'afo';
}
/** Refuse an entry that goes outside the SD's saved plan for its day (see sprayPlanGate_). `others` = the day's other lines of this save (this event left out), `mine` = this event's lines. */
function sprayPlanCheck_(c, date, method, byManual, mine, others, idx) {
  if (byManual || c.isAdmin) return;
  const gate = sprayPlanGate_(c, date),
    g = gate && gate[method];
  if (!g || !g.on) return;
  const label = function (id) {
    return idx[id] ? fieldLabel_(idx[id]) : id;
  };
  const used = {};
  others.forEach(function (l) {
    if (l.date === date && l.method === method && !isByManual_(l)) used[l.field_id] = (used[l.field_id] || 0) + (Number(l.area_ha) || 0);
  });
  const estate = isEstateRole_(c); // an assistant field officer or a field officer may add a field the SD did not plan (the plus button); a pilot may not
  mine.forEach(function (l) {
    const p = g.fields[l.field_id];
    if (!p && estate) return; // (a field outside the plan has no planned ha to hold it to)
    if (!p) fail_(label(l.field_id) + ' is not in the SD plan for ' + date + '. Only the planned fields can be entered that day.', 'VALIDATION');
    const total = (used[l.field_id] || 0) + (Number(l.area_ha) || 0);
    if (total > p.ha + PLAN_TOL_ + 1e-9)
      fail_(label(l.field_id) + ': the SD planned ' + round_(p.ha, 2) + ' ha for ' + date + ' (' + method.toLowerCase() + '), and ' + round_(total, 2) + ' ha would be entered.', 'VALIDATION');
  });
}

/** Check one spray event and work out what it would change. NOTHING is written.
 *  opts (used by the Drone sheet, which saves its Morning and Evening events together): others = the lines the event has to fit with instead of every other event of the sheet
 *  (the sheet's own events are left out and replaced by the ones already planned), row = the sheet row a new event will get. */
function planEvent_(c, ev, opts) {
  opts = opts || {};
  const params = getParams_(todayStr_());
  entryDateCheck_(ev.date, params);
  const id = String(ev.event_id || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) fail_('The spray event has no valid id.', 'VALIDATION');
  const idx = fieldIndex_(),
    fl = eventFields_(c, ev, idx),
    byManual = eventByManual_(c, ev), // the drone part sprayed by the manual crew (a released field): a Drone event of the part, with the crew of a Manual one
    method = byManual ? 'Drone' : eventMethod_(c, ev, fl);
  const crew = eventCrew_(ev, byManual ? 'Manual' : method); // the crew and the time

  const events = dbAll_(SHEETS.SPRAY_EVENTS),
    existing = existingEvent_(c, ev, id, events);
  if (existing && isByManual_(existing) !== byManual) fail_('An entry cannot change from drone to manual crew or back. Delete it and enter it again.', 'VALIDATION');
  const all = sprayLinesWithOrder_(events),
    oldLines = all.filter(function (l) {
      return l.event_id === id;
    }),
    others = opts.others
      ? opts.others
      : all.filter(function (l) {
          return l.event_id !== id;
        }),
    byField = groupBy_(others, function (l) {
      return l.field_id;
    });
  if (
    existing &&
    !oldLines.every(function (l) {
      return idx[l.field_id] && inScope_(c, idx[l.field_id]);
    })
  )
    fail_('This event includes fields that are not yours.', 'FORBIDDEN');
  if (byManual && typeof releaseCheck_ === 'function')
    releaseCheck_(
      ev.date,
      fl
        .map(function (x) {
          return x.f.field_id;
        })
        .filter(function (fid) {
          return !oldLines.some(function (l) {
            return l.field_id === fid;
          });
        }),
      idx
    ); // (on the server only: a phone does not hold the releases; the server checks again when the entry arrives)
  const block = BLOCKS.indexOf(ev.block) >= 0 ? ev.block : '',
    myRow = existing ? existing._row : opts.row || sheet_(SHEETS.SPRAY_EVENTS).getLastRow() + 1,
    myRank = byManual ? BLOCKS.length + 1 : blockRank_(block),
    myKey = ordKey_(ev.date, myRow, myRank);

  const lines = fl.map(function (x) {
    const f = x.f,
      label = fieldLabel_(f),
      ext = partHa_(f, method);
    if (ext < MIN_LINE_HA) fail_(label + ': no part of this field is sprayed by ' + method.toLowerCase() + '.', 'VALIDATION');
    const before = (byField[f.field_id] || []).filter(function (l) {
      return l._key < myKey;
    }); // what the field had before this event, on the day and in the order of the day (the Morning block before the Evening block)
    const pp = partProgress_(f, method, progressAt_(before, f, ev.date, params.spray_round_reset_days));
    const a = lineArea_(label, method, f.method === 'Mixed', ext, pp, x.pct);
    return {
      f: f,
      area: a.area,
      pct_total: a.pct_total,
      old: oldLines.filter(function (l) {
        return l.field_id === f.field_id;
      })[0]
    };
  });
  // replay: the fields of this event (before and after the change) must still make sense with every other event in place
  const touched = {};
  lines.forEach(function (l) {
    touched[l.f.field_id] = true;
  });
  oldLines.forEach(function (l) {
    touched[l.field_id] = true;
  });
  const enteredAt = existing ? existing.entered_at : nowIso_();
  const mine = lines.map(function (l) {
    return {
      field_id: l.f.field_id,
      date: ev.date,
      method: method,
      area_ha: l.area,
      entered_at: enteredAt,
      _ord: myRow,
      _rank: myRank,
      _key: myKey,
      event_id: id
    };
  });
  checkReplay_('spray', all, others.concat(mine), idx, Object.keys(touched));
  sprayPlanCheck_(c, ev.date, method, byManual, mine, others, idx);

  const total = round_(
    lines.reduce(function (t, l) {
      return t + l.area;
    }, 0),
    3
  );
  return {
    ev: ev,
    id: id,
    method: method,
    byManual: byManual,
    block: block,
    crew: crew,
    existing: existing,
    oldLines: oldLines,
    lines: lines,
    total: total,
    idx: idx,
    touched: touched,
    mine: mine,
    events: events,
    params: params
  };
}

/** Write a planned event with its compounds: the flags first (an event far from the plan is flagged, never refused), then the rows. Returns the result for the phone. */
function finishEvent_(c, p, mix) {
  const unusual = eventFlags_(p.params, p.byManual ? 'Manual' : p.method, p.total, p.crew.hours, p.events, p.id, mix, p.ev.date);
  if (p.byManual) unusual.flags.unshift(MANUAL_CREW_FLAG);
  persistEvent_(c, {
    ev: p.ev,
    id: p.id,
    method: p.method,
    byManual: p.byManual,
    block: p.block,
    mix: mix,
    crew: p.crew,
    existing: p.existing,
    oldLines: p.oldLines,
    lines: p.lines,
    total: p.total,
    flags: unusual.flags,
    plan: unusual.plan,
    idx: p.idx,
    touched: p.touched
  });
  return {
    saved: 1,
    replaced: p.existing ? 1 : 0,
    event_id: p.id,
    fields: p.lines.length,
    total_ha: p.total,
    warnings: unusual.flags.filter(function (x) { return x !== MANUAL_CREW_FLAG; }).length ? [unusual.flags.filter(function (x) { return x !== MANUAL_CREW_FLAG; }).join('; ')] : []
  };
}

/** Save a spray event (new, or the same event again edited). Everything is checked before anything is written. */
function saveEvent_(c, ev) {
  const mix = parseMix_(ev); // the four compounds (or, from an older phone, one total kg)
  const again = repeatedEventOf_(c, ev); // the same event sent again replaces the earlier one (no error, nothing counted twice)
  if (again) ev = Object.assign({}, ev, { event_id: again.event_id });
  const out = finishEvent_(c, planEvent_(c, ev), mix);
  if (again) out.repeated = true;
  return out;
}

// ---------------------------------------------------------------- the Drone sheet
/** The Drone sheet is ONE sheet for a day for the whole estate: the drones, our helpers and the kilometres once for the day, a Morning block and an Evening block (each with its start and end time and the
 *  fields sprayed with the % of the drone part each reached), and the foliar material of the day. It is saved as up to two ordinary Drone events (block = Morning / Evening, ids DSH-<date>-M / -E):
 *  so the rounds, the running % of a field, the replay checks, the cost and every report keep working on events. The drones, helpers and km are written the same on both events and counted ONCE for the day
 *  (droneDayFigures_). The day's material is shared between the two events, and between their fields, by hectares. A block with no fields is not an event: saving the sheet without it deletes it. */
function sheetPrefix_(method) {
  return method === 'Manual' ? 'MSH-' : 'DSH-'; // the Manual sheet (the SD's) is built the same way as the Drone sheet: ids MSH-<date>-M / -E
}
/** The id of a sheet block. The DRONE sheet is one per day for the estate (the pilot's). The MANUAL sheet is one per day PER PERSON: every field officer has their own (MSH-<date>-M-<username>), otherwise the
 *  second field officer of a day would find the first one's block and be refused ('fields that are not yours'). `owner` = the username (Manual only). */
function sheetEventId_(date, block, method, owner) {
  return sheetPrefix_(method) + date + (block === 'Morning' ? '-M' : '-E') + (method === 'Manual' && owner ? '-' + String(owner).replace(/[^A-Za-z0-9_.]/g, '') : '');
}
/** The live event of a block of the day's sheet (null when the block has none). */
function sheetEventOf_(events, date, block, method, owner) {
  return (
    events.filter(function (e) {
      return e.date === date && e.block === block && e.status === 'Active' && String(e.event_id).indexOf(sheetPrefix_(method)) === 0 && (method !== 'Manual' || String(e.entered_by) === String(owner));
    })[0] || null
  );
}
/** The id for a block's event: the live one's, else a new one (a block that was deleted and added again gets a new id, so the deleted event stays in the audit trail). */
function sheetNewId_(events, date, block, method, owner) {
  const base = sheetEventId_(date, block, method, owner);
  const used = events.filter(function (e) {
    return String(e.event_id).indexOf(base) === 0;
  }).length;
  return used ? base + '-' + (used + 1) : base;
}
const SHEET_MIX_KEYS = ['zinc_kg', 'epsom_kg', 'wuxal_kg', 'fourth_kg', 'fourth_name'];

/** The sheet of a day for one method. Drone: drones, helpers and km once for the day. Manual: the workers of each block (a block is a crew: workers, start and end time, fields). `method` is 'Drone' or 'Manual'. */
function saveDroneSheet_(c, sh, method) {
  method = method === 'Manual' ? 'Manual' : 'Drone';
  if (allowedMethods_(c).indexOf(method) < 0) fail_('Your job role does not record ' + (method === 'Drone' ? 'drone' : 'manual') + ' spraying.', 'FORBIDDEN');
  const params = getParams_(todayStr_());
  entryDateCheck_(sh.date, params);
  const blockIn = { Morning: sh.morning || null, Evening: sh.evening || null };
  const used = BLOCKS.filter(function (b) {
    return blockIn[b] && Array.isArray(blockIn[b].lines) && blockIn[b].lines.length > 0;
  });
  if (!used.length) {
    // nothing left on the sheet: the day's sheet is deleted
    let n = 0;
    BLOCKS.forEach(function (b) {
      const e = sheetEventOf_(dbAll_(SHEETS.SPRAY_EVENTS), sh.date, b, method, c.user.username);
      if (e) {
        deleteEvent_(c, e.event_id, 'Sheet emptied by ' + c.user.username, false);
        n++;
      }
    });
    if (!n) fail_('Add at least one field to the Morning or the Evening block.', 'VALIDATION');
    return { saved: 0, deleted: n, total_ha: 0, warnings: [] };
  }
  const drone = method === 'Drone',
    drones = drone ? cleanNum_(sh.drones, 'Number of drones', { required: true, min: 1, max: 50, int: true }) : 0,
    helpers = drone ? cleanNum_(sh.helpers, 'Our helpers', { required: true, min: 0, max: 20, int: true }) : '',
    km = drone ? cleanNum_(sh.km, 'Distance driven (km)', { required: true, min: 0, max: 2000 }) : '';
  const events = dbAll_(SHEETS.SPRAY_EVENTS);
  const existingBy = {};
  BLOCKS.forEach(function (b) {
    existingBy[b] = sheetEventOf_(events, sh.date, b, method, c.user.username);
  });
  if (used.length === 2) {
    const m = blockIn.Morning,
      e = blockIn.Evening;
    if (isTime_(m.end_time) && isTime_(e.start_time) && minutes_(e.start_time) < minutes_(m.end_time))
      fail_('The Evening block must start after the Morning block ends.', 'VALIDATION');
  }
  // the day's material: the four compounds of the whole day (kg), all four given, the total above 0
  const mix = parseMix_(Object.assign({}, sh.mix || {}, { legacy: undefined }));
  if (mix.legacy) fail_('Enter the kg of each of the four compounds used on the day.', 'VALIDATION');

  // plan every block together: the sheet's own events leave the picture, and each planned block is added back for the next one
  const ownIds = BLOCKS.filter(function (b) {
    return existingBy[b];
  }).map(function (b) {
    return existingBy[b].event_id;
  });
  const all = sprayLinesWithOrder_(events);
  let others = all.filter(function (l) {
    return ownIds.indexOf(l.event_id) < 0;
  });
  let row = sheet_(SHEETS.SPRAY_EVENTS).getLastRow();
  const planned = [],
    toDelete = [];
  BLOCKS.forEach(function (b) {
    if (used.indexOf(b) < 0) {
      if (existingBy[b]) toDelete.push(b);
      return;
    }
    const bl = blockIn[b];
    let blLines = bl.lines;
    if (b === 'Evening') {
      // A Morning line that left only a few square metres of a part (within ROUND_TOL) is stored as the WHOLE part, so an Evening line of the same sheet that finishes that part ("100 %") has nothing
      // left to do: it is dropped instead of refusing the whole sheet ("already fully sprayed earlier today"). Found by tests/ops-sim.js.
      const mp = planned.filter(function (x) {
        return x.block === 'Morning';
      })[0];
      if (mp)
        blLines = blLines.filter(function (l) {
          const asked = Number(l.pct);
          if (!(asked >= ALL_PCT - 0.1)) return true;
          const closedByRound = mp.lines.some(function (x) {
            return x.f.field_id === l.field_id && x.pct_total >= ALL_PCT - 0.1;
          });
          const morningAsked = (blockIn.Morning.lines || []).filter(function (m) {
            return m.field_id === l.field_id;
          })[0];
          return !(closedByRound && morningAsked && Number(morningAsked.pct) < ALL_PCT - 0.1);
        });
      if (!blLines.length) {
        if (existingBy[b]) toDelete.push(b);
        return;
      }
    }
    const ev = {
      event_id: existingBy[b] ? existingBy[b].event_id : sheetNewId_(events, sh.date, b, method, c.user.username),
      date: sh.date,
      method: method,
      block: b,
      drones: drones,
      men: drone ? undefined : bl.men,
      helpers: helpers,
      km: km,
      start_time: bl.start_time,
      end_time: bl.end_time,
      lines: blLines
    };
    if (!existingBy[b]) row++;
    const p = planEvent_(c, ev, { others: others, row: existingBy[b] ? undefined : row });
    others = others.concat(p.mine);
    planned.push(p);
  });
  // an empty block that was saved before is deleted: the others must still make sense without it
  toDelete.forEach(function (b) {
    const gone = all.filter(function (l) {
      return l.event_id === existingBy[b].event_id;
    });
    const touched = {};
    gone.forEach(function (l) {
      touched[l.field_id] = true;
    });
    checkReplay_('spray', all, others, fieldIndex_(), Object.keys(touched));
  });

  // share the day's material by hectares: first between the blocks, then (by persistEvent_) between the fields of a block
  const dayHa = planned.reduce(function (t, p) {
    return t + p.total;
  }, 0);
  const keys = ['zinc', 'epsom', 'wuxal', 'fourth'],
    share = {};
  keys.forEach(function (k) {
    share[k] = shareOut_(
      mix[k],
      planned.map(function (p) {
        return p.total;
      })
    );
  });
  toDelete.forEach(function (b) {
    deleteEvent_(c, existingBy[b].event_id, 'Block left out of the sheet by ' + c.user.username, false);
  });
  const results = planned.map(function (p, i) {
    const m = { legacy: false, fourth_name: mix.fourth_name };
    keys.forEach(function (k) {
      m[k] = share[k][i];
    });
    m.total = round_(m.zinc + m.epsom + m.wuxal + m.fourth, 3);
    // the plan check looks at the whole day (the compounds are the day's, not one block's)
    return finishEvent_(c, p, m);
  });
  audit_(c.user.username, drone ? 'DRONE_SHEET_SAVE' : 'MANUAL_SHEET_SAVE', drone ? 'drone_sheet' : 'manual_sheet', sh.date, {
    date: sh.date,
    drones: drones,
    helpers: helpers,
    km: km,
    blocks: used,
    ha: round_(dayHa, 3),
    mix: [mix.zinc, mix.epsom, mix.wuxal, mix.fourth_name + ' ' + mix.fourth]
  });
  return {
    saved: planned.length,
    replaced: planned.filter(function (p) {
      return p.existing;
    }).length,
    event_ids: planned.map(function (p) {
      return p.id;
    }),
    total_ha: round_(dayHa, 3),
    warnings: results.reduce(function (w, r) {
      return w.concat(r.warnings);
    }, [])
  };
}
/** The day figures of a list of Drone events: drones, EPP helpers and km. An event of the Drone sheet (block set) carries the figures of the WHOLE day, the same on both blocks, so they count once;
 *  an older event (no block) is one division's own team and adds. told = whether any event said it (a blank is "not told": the usual value then stands). */
function droneDayFigures_(events) {
  const told = function (v) {
    return v !== '' && v !== null && v !== undefined && isFinite(Number(v));
  };
  const out = { drones: 0, helpers: 0, km: 0, helpersTold: false, kmTold: false, helpersMissing: false, kmMissing: false };
  let sd = 0,
    sh = 0,
    sk = 0,
    sheet = false;
  events.forEach(function (e) {
    if (e.method !== 'Drone' || isByManual_(e)) return; // (the drone part sprayed by the manual crew had no drone, helper or vehicle)
    if (e.block) {
      sheet = true;
      sd = Math.max(sd, Number(e.drones) || 0);
      if (told(e.helpers)) {
        sh = Math.max(sh, Number(e.helpers));
        out.helpersTold = true;
      }
      if (told(e.km)) {
        sk = Math.max(sk, Number(e.km));
        out.kmTold = true;
      }
      return;
    }
    out.drones += Number(e.drones) || 0;
    if (told(e.helpers)) {
      out.helpers += Number(e.helpers);
      out.helpersTold = true;
    } else out.helpersMissing = true;
    if (told(e.km)) {
      out.km += Number(e.km);
      out.kmTold = true;
    } else out.kmMissing = true;
  });
  if (sheet) {
    out.drones += sd;
    out.helpers += sh;
    out.km += sk;
  }
  return out;
}
function api_saveDroneSheet(token, sh) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.drone']);
    return withLock_(function () {
      return saveDroneSheet_(c, sh || {}, 'Drone');
    });
  });
}

function api_saveManualSheet(token, sh) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.manual']);
    return withLock_(function () {
      return saveDroneSheet_(c, sh || {}, 'Manual');
    });
  });
}

function api_deleteSprayEvent(token, eventId) {
  return wrap_(function () {
    const c = authz_(token, SPRAY_ENTRY_TASKS);
    return withLock_(function () {
      return deleteEvent_(c, String(eventId || ''), 'Deleted by ' + c.user.username, false);
    });
  });
}

/** Void an event and all its field lines. adminMode (from the Records screen) skips the "today only" rule but not the lock or the "latest event" rule. */
function deleteEvent_(c, id, reason, adminMode) {
  const params = getParams_(todayStr_()),
    today = todayStr_();
  const events = dbAll_(SHEETS.SPRAY_EVENTS),
    e = events.filter(function (x) {
      return x.event_id === id;
    })[0];
  if (!e || e.status !== 'Active') fail_('Spray event not found.', 'VALIDATION');
  lockCheck_(e.date, params);
  const idx = fieldIndex_(),
    all = sprayLinesWithOrder_(events),
    mine = all.filter(function (l) {
      return l.event_id === id;
    });
  if (!adminMode && e.date < addDays_(today, -params.sync_grace_days))
    fail_('Past days are view only. Data can only be changed for today.', 'VALIDATION');
  if (
    !mine.every(function (l) {
      return idx[l.field_id] && inScope_(c, idx[l.field_id]);
    })
  )
    fail_('This event includes fields that are not yours.', 'FORBIDDEN');
  if (!adminMode && allowedMethods_(c).indexOf(shownMethod_(e)) < 0) fail_('Your job role does not record this kind of spray event.', 'FORBIDDEN');
  const touched = {};
  mine.forEach(function (l) {
    touched[l.field_id] = true;
  });
  checkReplay_(
    'spray',
    all,
    all.filter(function (l) {
      return l.event_id !== id;
    }),
    idx,
    Object.keys(touched)
  );
  const now = nowIso_();
  dbUpdate_(SHEETS.SPRAY_EVENTS, e._row, { status: 'Voided', void_reason: reason, edited_by: c.user.username, edited_at: now });
  mine.forEach(function (l) {
    dbUpdate_(SHEETS.SPRAY, l._row, { status: 'Voided', void_reason: reason, edited_by: c.user.username, edited_at: now });
  });
  recomputePct_(Object.keys(touched), idx);
  audit_(c.user.username, 'SPRAY_EVENT_DELETE', 'spray_event', id, {
    date: e.date,
    kg: e.kg_applied,
    ha: e.total_ha,
    fields: mine.length,
    reason: reason
  });
  return true;
}

// ---- Sync.gs
/**
 * The change feed and the doors a phone uses to keep its own copy of the data (see OFFLINE_REDESIGN_PLAN.md).
 *
 * Every phone holds a copy of the tables its account may see and runs the app's own code on that copy. This file is the server's half:
 *   api_syncPlan      what to copy (the tables, the layout, the epoch, the scope of this account)
 *   api_syncSnapshot  a whole table, a page at a time (the first copy, or after something that makes every copy untrustworthy)
 *   api_syncPull      only the rows written since the phone last asked, from the Changes sheet (written by the central writers in Util.gs)
 *   api_submitOp      the one door for an operation made on the phone (it may arrive more than once: it is done once)
 *   api_deviceKey / api_revokeDevice   a long-lived key per phone, valid for the sync doors only (a session lasts 6 hours at most)
 * What a phone may hold is decided here, per account: only the fields it may see and what belongs to them, no password data, no prices unless the account sees the whole estate.
 */

/** The tables a phone holds a copy of (the Audit, Changes, Devices and OpLog sheets never leave the server). */
const SYNC_TABLES = [
  SHEETS.ESTATE,
  SHEETS.DIVISIONS,
  SHEETS.FIELDS,
  SHEETS.ROLES,
  SHEETS.USERS,
  SHEETS.PARAMS,
  SHEETS.SPRAY_EVENTS,
  SHEETS.SPRAY,
  SHEETS.LEAF,
  SHEETS.PLANS,
  SHEETS.TEMPLATE,
  SHEETS.STAMPS,
  SHEETS.MANUAL_PLAN, // the SD's manual plan: the phone needs it to limit a manual entry to the planned fields
  SHEETS.PLUCK_PLAN // the SD's plucking plan: the AFOs' Tomorrow's plan page
];
const SYNC_FORMAT = 1; // changes when the way a copy is made changes: every phone then takes everything again
const SYNC_OVERLAP_MS = 60000; // a pull also reads the last minute again (a slow request may write a little after a faster one): rows are replaced by key, so this is harmless
const SYNC_PAGE_ROWS = 1500; // rows in one snapshot answer
const SYNC_MAX_CHANGED = 3000; // more changed rows than this in one pull: the phone takes a snapshot instead
const SYNC_KEEP_CHANGES = 20000; // the Changes sheet keeps about this many rows
const DEVICE_DAYS = 60; // a phone's key lasts this long after its last use
const DEVICE_TOUCH_MS = 12 * 3600000; // the last-use time is written at most this often
const OPS_QUEUEABLE = ['api_saveSprayEvent', 'api_saveDroneSheet', 'api_saveManualSheet', 'api_deleteSprayEvent', 'api_savePluck', 'api_voidRecord', 'api_editRecord', 'api_moveFoliarStamp'];
const OPS_FINAL_CODES = ['VALIDATION', 'FORBIDDEN', 'ERROR', 'LOCKED', 'NOT_FOUND']; // an operation the server REFUSED for good is remembered as done; a busy or unexpected answer is not (the phone tries again)
let DEVICE_AUTH_ = false; // true only while a sync door runs: then a phone's key is accepted in place of a session token

// ---------- epoch, floor
function epoch_() {
  return PropertiesService.getScriptProperties().getProperty('SYNC_EPOCH') || '0';
}
/** Something happened that the change feed cannot describe (setup, an import, a reset, a failed feed write): every phone takes everything again. */
function bumpEpoch_() {
  PropertiesService.getScriptProperties().setProperty('SYNC_EPOCH', String(Date.now()));
}
function feedFloor_() {
  return Number(PropertiesService.getScriptProperties().getProperty('SYNC_FLOOR') || 0);
}
/** Keep the Changes sheet short: the oldest rows go; a phone that has not asked since before the oldest row left takes a snapshot. */
function pruneChanges_(sh) {
  const n = sh.getLastRow();
  if (n < SYNC_KEEP_CHANGES * 1.5) return;
  const drop = n - 1 - SYNC_KEEP_CHANGES;
  const nextAt = sh.getRange(2 + drop, 1, 1, 1).getValues()[0][0];
  PropertiesService.getScriptProperties().setProperty('SYNC_FLOOR', String(nextAt));
  sh.deleteRows(2, drop);
}

// ---------- what this account may hold
/** The fields the account may see, and whether it sees everything. sig changes when that set changes: the phone then takes a snapshot, because rows that were never its own before are not in the feed. */
function syncScope_(c) {
  const all = !!(c.isAdmin || c.role.field_scope === 'all');
  const fields = {};
  fieldsAll_().forEach(function (f) {
    if (all || inScope_(c, f)) fields[f.field_id] = true;
  });
  const estate = !!(c.isAdmin || hasTask_(c, 'monitor.daily')); // prices, wages: only for an account that sees the whole estate
  const ids = Object.keys(fields).sort();
  const sig = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify([SYNC_FORMAT, all, estate, c.user.user_id, ids]))
  ).slice(0, 16);
  return { all: all, estate: estate, fields: fields, sig: sig };
}
/** The spray events with at least one line on a field the account may see (all lines of such an event come along). */
function syncEventsOf_(scope) {
  const out = {};
  dbAll_(SHEETS.SPRAY).forEach(function (l) {
    if (l.event_id && scope.fields[l.field_id]) out[l.event_id] = true;
  });
  return out;
}
const SYNC_PRIVATE_GROUPS = [
  'Drone spray cost calculation',
  'Manual spray cost calculation',
  'Foliar spray material cost calculation',
  'Other parameters'
]; // parameter groups that hold money
function syncPrivateKeys_() {
  const out = {};
  PARAMS.forEach(function (d) {
    if (SYNC_PRIVATE_GROUPS.indexOf(d.group) >= 0) out[d.key] = true;
  });
  return out;
}
/** What the phone receives for one row: the row as a list in the sheet's column order, or null when the account may not hold it. */
function syncRow_(c, scope, look, table, o) {
  switch (table) {
    case SHEETS.FIELDS:
      if (!scope.all && !scope.fields[o.field_id]) return null;
      break;
    case SHEETS.LEAF:
      if (!scope.all && !scope.fields[o.field_id]) return null;
      break;
    case SHEETS.SPRAY_EVENTS:
      if (!scope.all && !look.events[o.event_id]) return null;
      break;
    case SHEETS.SPRAY:
      if (!scope.all && !scope.fields[o.field_id] && !(o.event_id && look.events[o.event_id])) return null;
      break;
    case SHEETS.USERS:
      o = Object.assign({}, o, { pw_hash: '', failed_count: '', locked_until: '', last_login: '' }); // the staff list (names) is shown on screens; nothing to log in with
      if (o.user_id !== c.user.user_id) o.must_change = false;
      break;
    case SHEETS.PARAMS:
      if (!scope.estate && look.privateKeys[o.key]) return null;
      break;
  }
  return toRow_(table, o);
}
function syncLook_(scope) {
  return { events: scope.all ? {} : syncEventsOf_(scope), privateKeys: syncPrivateKeys_() };
}
/** A short signature of the layout of the synced tables. Plain JavaScript on purpose: the phone computes the same one from its own copy of the code and refuses to work on a copy
 *  whose layout the server has since changed (it waits for the app to update). */
function syncSchemaSig_() {
  const text = JSON.stringify(
    SYNC_TABLES.map(function (t) {
      return [t, SCHEMA[t]];
    })
  );
  let h = 2166136261;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 16777619) >>> 0;
  }
  return SYNC_FORMAT + '-' + h.toString(36);
}
/** Run a sync door: a phone's key is accepted for the length of it. */
function inSyncDoor_(fn) {
  DEVICE_AUTH_ = true;
  try {
    return fn();
  } finally {
    DEVICE_AUTH_ = false;
  }
}

// ---------- the doors
function api_syncPlan(auth) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth);
      const scope = syncScope_(c);
      return {
        fmt: SYNC_FORMAT,
        schema: syncSchemaSig_(),
        tz: tz_(),
        epoch: epoch_(),
        floor: feedFloor_(),
        now: Date.now(),
        scope: scope.sig,
        tables: SYNC_TABLES.slice(),
        me: meOf_(c)
      };
    });
  });
}

/** A whole table as this account may hold it, a page at a time. `now` (taken before reading) is what the phone asks from next time. */
function api_syncSnapshot(auth, table, from) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth);
      table = String(table || '');
      if (SYNC_TABLES.indexOf(table) < 0) fail_('Unknown table.', 'VALIDATION');
      const now = Date.now(),
        scope = syncScope_(c),
        look = syncLook_(scope);
      const rows = [];
      dbAll_(table).forEach(function (o) {
        const r = syncRow_(c, scope, look, table, o);
        if (r) rows.push(r);
      });
      const start = Math.max(0, Number(from) || 0),
        page = rows.slice(start, start + SYNC_PAGE_ROWS);
      return {
        table: table,
        rows: page,
        more: start + page.length < rows.length,
        next: start + page.length,
        total: rows.length,
        now: now,
        epoch: epoch_(),
        scope: scope.sig
      };
    });
  });
}

/** The rows written since `since` (a server time from an earlier answer): changed rows as lists, deleted (or no longer visible) keys. snapshot:true = take every table again. */
function api_syncPull(auth, since, epochSeen, scopeSeen) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth);
      const now = Date.now(),
        scope = syncScope_(c),
        epoch = epoch_();
      const out = { now: now, epoch: epoch, scope: scope.sig, snapshot: false, rows: {}, deleted: {} };
      since = Number(since) || 0;
      if (!since || String(epochSeen) !== epoch || String(scopeSeen) !== scope.sig || since - SYNC_OVERLAP_MS < feedFloor_()) {
        out.snapshot = true;
        return out;
      }
      const from = since - SYNC_OVERLAP_MS;
      const sh = sheet_(SHEETS.CHANGES),
        n = sh.getLastRow();
      const keys = {};
      let count = 0;
      if (n >= 2) {
        const all = sh.getRange(2, 1, n - 1, 4).getValues();
        for (let i = all.length - 1; i >= 0; i--) {
          if (Number(all[i][0]) < from) continue; // (rows are written in time order, but a slower request may log a moment late: read them all)
          const t = String(all[i][1]);
          if (SYNC_TABLES.indexOf(t) < 0) continue;
          const set = keys[t] || (keys[t] = {});
          if (!set[all[i][2]]) {
            set[all[i][2]] = true;
            count++;
          }
        }
      }
      if (count > SYNC_MAX_CHANGED) {
        out.snapshot = true;
        return out;
      }
      const look = syncLook_(scope);
      Object.keys(keys).forEach(function (t) {
        const byKey = {};
        dbAll_(t).forEach(function (o) {
          byKey[String(o[SCHEMA[t][0]])] = o;
        });
        Object.keys(keys[t]).forEach(function (k) {
          const o = byKey[k],
            r = o ? syncRow_(c, scope, look, t, o) : null;
          if (r) (out.rows[t] = out.rows[t] || []).push(r);
          else (out.deleted[t] = out.deleted[t] || []).push(k);
        });
      });
      return out;
    });
  });
}

/** The current version of named rows (the phone asks for the rows an operation of its own touched, once the server has answered that operation): keys = { table: [key, ...] }. */
function api_syncRows(auth, keys) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth);
      const scope = syncScope_(c),
        look = syncLook_(scope),
        out = { rows: {}, missing: {} };
      keys = keys && typeof keys === 'object' ? keys : {};
      Object.keys(keys).forEach(function (t) {
        if (SYNC_TABLES.indexOf(t) < 0 || !Array.isArray(keys[t])) return;
        const byKey = {};
        dbAll_(t).forEach(function (o) {
          byKey[String(o[SCHEMA[t][0]])] = o;
        });
        keys[t].slice(0, SYNC_MAX_CHANGED).forEach(function (k) {
          const o = byKey[String(k)],
            r = o ? syncRow_(c, scope, look, t, o) : null;
          if (r) (out.rows[t] = out.rows[t] || []).push(r);
          else (out.missing[t] = out.missing[t] || []).push(String(k));
        });
      });
      return out;
    });
  });
}

// ---------- a phone's key
function isDeviceKey_(t) {
  return typeof t === 'string' && t.length === 64 && t.indexOf('dk_') === 0;
}
function deviceKeyHash_(key) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, key));
}
function isoIn_(ms) {
  return Utilities.formatDate(new Date(Date.now() + ms), tz_(), "yyyy-MM-dd'T'HH:mm:ss");
}
/** The account a phone's key belongs to ('' when the key is unknown, revoked or too old). */
function deviceUserId_(key) {
  const hash = deviceKeyHash_(key),
    cache = CacheService.getScriptCache(),
    ck = 'DV_' + hash;
  const hit = cache.get(ck);
  if (hit) return hit;
  const row = dbAll_(SHEETS.DEVICES).filter(function (r) {
    return r.key_hash === hash && !r.revoked;
  })[0];
  if (!row || row.expires < nowIso_()) return '';
  cache.put(ck, row.user_id, 300);
  if (!row.last_used || row.last_used < isoIn_(-DEVICE_TOUCH_MS))
    dbUpdate_(SHEETS.DEVICES, row._row, { last_used: nowIso_(), expires: isoIn_(DEVICE_DAYS * 86400000) });
  return row.user_id;
}
/** A new key for this phone. Needs a normal login (a session), so it is made right after the person has typed the password. */
function api_deviceKey(token, label) {
  return wrap_(function () {
    const c = authz_(token);
    const key = 'dk_' + (Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '')).slice(0, 61);
    const id = newId_('DEV');
    withLock_(function () {
      dbAppend_(SHEETS.DEVICES, [
        {
          device_id: id,
          key_hash: deviceKeyHash_(key),
          user_id: c.user.user_id,
          label: cleanText_(label, 60, 'Label'),
          created_at: nowIso_(),
          last_used: nowIso_(),
          expires: isoIn_(DEVICE_DAYS * 86400000),
          revoked: ''
        }
      ]);
      audit_(c.user.username, 'DEVICE_ADD', 'device', id, '');
    });
    return { device_id: id, key: key, days: DEVICE_DAYS };
  });
}
/** Sign this phone out of the sync (its key stops working). */
function api_revokeDevice(auth) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth, null, true);
      const hash = isDeviceKey_(auth) ? deviceKeyHash_(auth) : '';
      return withLock_(function () {
        const rows = dbAll_(SHEETS.DEVICES).filter(function (r) {
          return !r.revoked && (hash ? r.key_hash === hash : false);
        });
        rows.forEach(function (r) {
          dbUpdate_(SHEETS.DEVICES, r._row, { revoked: nowIso_() });
          CacheService.getScriptCache().remove('DV_' + r.key_hash);
        });
        audit_(c.user.username, 'DEVICE_REVOKE', 'device', rows.length ? rows[0].device_id : '', '');
        return { revoked: rows.length };
      });
    });
  });
}
/** Every phone of an account stops syncing (the account was disabled, or its password was reset). Call inside the lock. */
function revokeDevices_(userId) {
  dbAll_(SHEETS.DEVICES)
    .filter(function (r) {
      return r.user_id === userId && !r.revoked;
    })
    .forEach(function (r) {
      dbUpdate_(SHEETS.DEVICES, r._row, { revoked: nowIso_() });
      CacheService.getScriptCache().remove('DV_' + r.key_hash);
    });
}

// ---------- an operation made on a phone
/** Do an operation of a phone once, however often it arrives. fn is one of OPS_QUEUEABLE and is run for the account of the key exactly as the screen would. Answers {ok, data | error, code} of that function. */
function api_submitOp(auth, opId, fn, args) {
  return wrap_(function () {
    return inSyncDoor_(function () {
      const c = authz_(auth);
      settleSafe_();
      const id = String(opId || ''),
        name = String(fn || '');
      if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) fail_('Unknown action.', 'VALIDATION');
      if (OPS_QUEUEABLE.indexOf(name) < 0 || typeof globalThis[name] !== 'function') fail_('Unknown action.', 'VALIDATION');
      const done = function () {
        return dbAll_(SHEETS.OPLOG).filter(function (r) {
          return r.op_id === id;
        })[0];
      };
      const before = done();
      if (before) {
        if (before.user_id !== c.user.user_id) fail_('Unknown action.', 'VALIDATION'); // an id that somebody else used is not an answer for this person
        return JSON.parse(before.result);
      }
      let env = globalThis[name].apply(null, [auth].concat(Array.isArray(args) ? args : []));
      if (env && (env.ok || OPS_FINAL_CODES.indexOf(env.code) >= 0))
        withLock_(function () {
          // the same operation can arrive twice at the same moment (a double tap, the page and the service worker): the FIRST answer is the answer of both, so the second sender is never told "rejected"
          const first = done();
          if (first) {
            if (first.user_id === c.user.user_id) env = JSON.parse(first.result);
            return;
          }
          dbAppend_(SHEETS.OPLOG, [{ op_id: id, fn: name, user_id: c.user.user_id, result: JSON.stringify(env), at: nowIso_() }]);
          const sh = sheet_(SHEETS.OPLOG),
            n = sh.getLastRow();
          if (n > 6000) sh.deleteRows(2, n - 4001);
        });
      return env;
    });
  });
}

// ---- TomorrowPlan.gs
/** TOMORROW'S FOLIAR SPRAY, drone and manual (task foliar.tomorrow).
 *
 *  Each field has up to two PARTS: its drone part (drone_ha) and its manual part (the rest). For each part the screen knows
 *    plucked  = ha of the part plucked today or in the days before (`foliar_pluck_window_days`, 2 = today, yesterday, the day before; the plucked ha of the window, at most the part),
 *    sprayed  = ha of the part sprayed in the month of the spray day,
 *    left     = part - sprayed,
 *    available= the smaller of plucked and left (what can be planned for tomorrow without forcing).
 *  A CANDIDATE is a field plucked in the window that still has something left to spray in some part. A field with nothing left in any part is COMPLETE and only appears in the
 *  "completed so far" summary. Any field can still be added by force.
 *
 *  Saving the plan (api_saveTomorrowPlan) OVERRIDES the default plan for tomorrow:
 *   - the drone ha become stamps of tomorrow's morning / evening blocks on the foliar calendar (template_id 'SD:<date>', or 'SD:<date>:F' for a field added by force),
 *   - the manual ha are rows of the sheet ManualPlan,
 *   - the default stamps of a planned field are cut by the planned ha (tomorrow's first, then the later ones of the month; a stamp cut to nothing is voided),
 *   - every other default stamp of tomorrow moves to the next day of the month with room (moved_by 'auto: ...' marks it as moved automatically); one that finds no room stays,
 *   - what was cut and moved is written on the SD's first stamp (';c=' cuts, ';m=' moves), so saving again first puts everything back and then applies the new plan.
 *  Nothing is written when the plan breaks a limit (a block holds at most `foliar_block_max_ha`, a day `foliar_day_max_ha`). */

const TP_TOL = 0.05;

/** Readjust the SD plans of days that have passed (server only; a failure here never stops the call that asked). */
function settleSafe_() {
  try {
    if (typeof settleSdPlans_ === 'function') settleSdPlans_(todayStr_());
  } catch (e) {
    /* the next call tries again; the reason is kept in the execution log so a repeating failure can be seen */
    if (typeof Logger !== 'undefined') Logger.log('settleSdPlans_ failed: ' + (e && e.message));
  }
}
function tpSdStamp_(s) {
  return String(s.template_id || '').indexOf('SD:') === 0;
}
function tpForced_(s) {
  return /^SD:\d{4}-\d{2}-\d{2}:F/.test(String(s.template_id || ''));
}

/** THE DAY BEING PLANNED. The plan is normally for tomorrow, but the SD may plan today (a plan made after midnight for this morning) or any day up to 14 days ahead. `req` = the day the page asks for.
 *  lenient: a missing or unusable day means tomorrow; strict (saving): a day that is not allowed fails (the page is out of date). The figures of a day D are those as they stand at the end of the day before it (D - 1),
 *  so the planning functions below are given addDays_(D, -1) as their "today". */
function tpPlanDay_(today, req, strict) {
  const r = String(req || '');
  if (!r) return addDays_(today, 1);
  if (/^\d{4}-\d{2}-\d{2}$/.test(r) && r >= today && r <= addDays_(today, 14)) return r;
  if (strict) fail_('The day has changed since this page was opened. Reload the page and plan again.', 'VALIDATION');
  return addDays_(today, 1);
}

/** Plucking, spraying and the parts of every field for the day after `today`. */
function tpFields_(today, params) {
  const tomorrow = addDays_(today, 1),
    month = monthKey_(tomorrow),
    win = Math.max(0, Math.round(Number(params.foliar_pluck_window_days) || 0)),
    from = addDays_(today, -win);
  const idx = fieldIndex_();
  const plucked = {},
    sprayed = {};
  dbAll_(SHEETS.LEAF).forEach(function (r) {
    if (r.status !== 'Active' || r.date < from || r.date > today) return;
    const ha = Number(r.area_ha) || 0;
    if (ha <= 0) return;
    const k = r.field_id + '|' + r.method;
    (plucked[k] = plucked[k] || []).push({ date: r.date, ha: ha });
  });
  const sprayRows = dbAll_(SHEETS.SPRAY).filter(function (l) {
    return l.date <= today; // (a spray planned or entered ahead of today does not count yet)
  });
  ['Drone', 'Manual'].forEach(function (method) {
    const lines = budgetLines_(sprayRows, idx, month, method); // the month's budget: a late finish of last month's part-sprayed field counts for last month
    Object.keys(lines).forEach(function (fid) {
      sprayed[fid + '|' + method] = lines[fid].reduce(function (n, l) {
        return n + l.ha;
      }, 0);
    });
  });
  const out = [];
  Object.keys(idx).forEach(function (id) {
    const f = idx[id];
    if (!f.active || !fieldComplete_(f)) return;
    const area = Number(f.area_ha) || 0,
      drone = Math.min(area, Number(f.drone_ha) || 0),
      manual = Math.max(0, round_(area - drone, 3));
    const parts = {};
    let lastDate = '',
      anyPlucked = false,
      anyLeft = false;
    [
      ['Drone', drone],
      ['Manual', manual]
    ].forEach(function (p) {
      if (p[1] <= 0) return;
      const pl = plucked[id + '|' + p[0]] || [],
        pluckedHa = Math.min(
          p[1],
          pl.reduce(function (t, x) {
            return t + x.ha;
          }, 0)
        ),
        sprayedHa = Math.min(p[1], sprayed[id + '|' + p[0]] || 0),
        left = Math.max(0, p[1] - sprayedHa);
      let avail = Math.min(pluckedHa, left);
      if (avail < TP_TOL) avail = 0;
      pl.forEach(function (x) {
        if (x.date > lastDate) lastDate = x.date;
      });
      if (pluckedHa >= TP_TOL) anyPlucked = true;
      if (left >= TP_TOL) anyLeft = true;
      parts[p[0]] = { ha: round_(p[1], 3), plucked_ha: round_(pluckedHa, 3), sprayed_ha: round_(sprayedHa, 3), left_ha: round_(left, 3), available_ha: round_(avail, 2) };
    });
    out.push({
      field_id: id,
      code: f.code,
      label: fieldLabel_(f),
      division_id: f.division_id,
      division: f.division,
      division_seq: f.division_seq,
      seq: f.seq,
      area_ha: area,
      parts: parts,
      last_plucked: anyPlucked ? lastDate : '',
      candidate: anyPlucked && anyLeft,
      complete: !anyLeft
    });
  });
  out.sort(function (a, b) {
    return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
  });
  return { tomorrow: tomorrow, month: month, from: from, window_days: win, fields: out };
}

/** Tomorrow's screen: the plan so far (drone and manual), the candidate fields by division (the SD's own first), every field for adding by force, and the completed-so-far summary. */
function api_tomorrowPlan(token) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.tomorrow']);
    settleSafe_();
    const today = todayStr_(),
      params = getParams_(today);
    const t = tpFields_(today, params);
    ensureMonth_(t.month, today);
    const rows = dbAll_(SHEETS.STAMPS);
    const own = userDivisions_(c.user) || [];
    const divs = {},
      order = [];
    const sumOf = function (list, part) {
      const o = { ha: 0, sprayed_ha: 0 };
      list.forEach(function (f) {
        if (f.parts[part]) {
          o.ha += f.parts[part].ha;
          o.sprayed_ha += f.parts[part].sprayed_ha;
        }
      });
      return { ha: round_(o.ha, 2), sprayed_ha: round_(o.sprayed_ha, 2) };
    };
    t.fields.forEach(function (f) {
      let d = divs[f.division_id];
      if (!d) {
        d = divs[f.division_id] = { division_id: f.division_id, name: f.division, abbr: divAbbr_(f.division), seq: f.division_seq, own: own.indexOf(f.division_id) >= 0, fields: [], all: [] };
        order.push(d);
      }
      d.all.push(f);
      if (f.candidate) d.fields.push(f);
    });
    order.sort(function (a, b) {
      return a.own !== b.own ? (a.own ? -1 : 1) : a.seq - b.seq;
    });
    const mine = stampsOfMonth_(t.month, rows).filter(function (s) {
      return s.date === t.tomorrow && tpSdStamp_(s);
    });
    const picks = {};
    const pick = function (id) {
      return picks[id] || (picks[id] = { field_id: id, am_ha: 0, pm_ha: 0, man_ha: 0, forced: false });
    };
    mine.forEach(function (s) {
      const p = pick(s.field_id);
      p[s.half === 'AM' ? 'am_ha' : 'pm_ha'] = round_(p[s.half === 'AM' ? 'am_ha' : 'pm_ha'] + s.ha, 3);
      if (tpForced_(s)) p.forced = true;
    });
    dbAll_(SHEETS.MANUAL_PLAN).forEach(function (m) {
      if (m.status === 'Active' && m.date === t.tomorrow) pick(m.field_id).man_ha = round_(pick(m.field_id).man_ha + (Number(m.ha) || 0), 3);
    });
    const defaults = stampsOfMonth_(t.month, rows).filter(function (s) {
      return s.date === t.tomorrow && !tpSdStamp_(s);
    });
    const fidx = fieldIndex_();
    const slim = function (f) {
      return { field_id: f.field_id, code: f.code, abbr: divAbbr_(f.division), label: f.label, division: f.division, area_ha: f.area_ha, parts: f.parts, last_plucked: f.last_plucked };
    };
    return {
      today: today,
      tomorrow: t.tomorrow,
      month: t.month,
      window_from: t.from,
      limits: { am_fill: Number(params.foliar_morning_fill_ha) || 4, block_max: Number(params.foliar_block_max_ha) || 4.5, day_max: Number(params.foliar_day_max_ha) || 9 },
      divisions: order
        .filter(function (d) {
          return d.fields.length;
        })
        .map(function (d) {
          return { division_id: d.division_id, name: d.name, abbr: d.abbr, own: d.own, fields: d.fields.map(slim) };
        }),
      all_fields: t.fields.map(slim),
      completed: {
        estate: { drone: sumOf(t.fields, 'Drone'), manual: sumOf(t.fields, 'Manual') },
        divisions: order.map(function (d) {
          return { name: d.name, abbr: d.abbr, drone: sumOf(d.all, 'Drone'), manual: sumOf(d.all, 'Manual') };
        }),
        fields: t.fields
          .filter(function (f) {
            return f.complete;
          })
          .map(function (f) {
            return { field_id: f.field_id, label: f.label, division: f.division };
          })
      },
      plan: Object.keys(picks).map(function (k) {
        return picks[k];
      }),
      default_blocks: defaults.map(function (s) {
        const f = fidx[s.field_id] || {};
        return { stamp_id: s.stamp_id, field_id: s.field_id, abbr: divAbbr_(f.division), code: f.code || '?', half: s.half, ha: Number(s.ha) || 0 };
      }),
      default_ha: round_(
        defaults.reduce(function (n, s) {
          return n + (Number(s.ha) || 0);
        }, 0),
        2
      )
    };
  });
}

/** Save the SD's plan for tomorrow: picks = [{field_id, am_ha, pm_ha, man_ha, forced}]. Replaces the SD's earlier plan, overrides the default plan (see the top of this file). An empty list clears it. */
function api_saveTomorrowPlan(token, p) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.tomorrow']);
    settleSafe_();
    p = p || {};
    const picksIn = Array.isArray(p.picks) ? p.picks : [];
    if (picksIn.length > 200) fail_('Too many fields.', 'VALIDATION');
    const today = todayStr_(),
      params = getParams_(today);
    const planDay = tpPlanDay_(today, p.tomorrow, true),
      asOf = addDays_(planDay, -1); // (the figures as they stand the evening before the planned day)
    ensureMonth_(monthKey_(planDay), today); // (before the lock: it takes the lock itself when a month has to be made)
    return withLock_(function () {
      const t = tpFields_(asOf, params);
      const tomorrow = t.tomorrow,
        by = c.user.username,
        now = nowIso_();
      const byId = {};
      t.fields.forEach(function (f) {
        byId[f.field_id] = f;
      });
      let table = null;
      const tableById = function () {
        if (!table) {
          table = {};
          tpTable_(asOf, params).fields.forEach(function (x) {
            table[x.field_id] = x;
          });
        }
        return table;
      };
      const clean = {},
        order = [];
      const num = function (v, name) {
        return round_(cleanNum_(v === '' || v === undefined || v === null ? 0 : v, name, { min: 0, max: 1000 }), 3);
      };
      picksIn.forEach(function (x, i) {
        x = x || {};
        const f = byId[String(x.field_id || '')];
        if (!f) fail_('Row ' + (i + 1) + ': this is not a field that can be planned.', 'VALIDATION');
        // the planning TABLE sends one drone figure per field (drone_ha, man_ha, pluck_drone_ha, pluck_man_ha): the blocks are made below; the old form sends am_ha / pm_ha
        const tableForm = x.drone_ha !== undefined || x.man_ha !== undefined && x.am_ha === undefined && x.pm_ha === undefined || x.pluck_ha !== undefined || x.pluck_drone_ha !== undefined || x.pluck_man_ha !== undefined;
        let am = tableForm ? 0 : num(x.am_ha, f.label + ' morning ha'),
          pm = tableForm ? 0 : num(x.pm_ha, f.label + ' evening ha'),
          man = num(x.man_ha, f.label + ' manual ha');
        let forced = x.forced === true || x.forced === 'true';
        let droneAll = 0,
          pluckAll = 0;
        if (tableForm) {
          const tf = tableById()[f.field_id];
          droneAll = num(x.drone_ha, f.label + ' drone ha');
          // plucking: ONE figure per field (pluck_ha); the first version sent one per part, they add up
          pluckAll = num(x.pluck_ha, f.label + ' plucking ha') + num(x.pluck_drone_ha, f.label + ' plucking ha') + num(x.pluck_man_ha, f.label + ' plucking ha');
          [
            ['Drone', droneAll],
            ['Manual', man]
          ].forEach(function (q) {
            if (q[1] < TP_TOL) return;
            const pt = tf && tf.parts[q[0]];
            if (!pt) fail_(f.label + ' has no ' + q[0].toLowerCase() + ' part.', 'VALIDATION');
            if (q[1] > pt.foliar.room_ha + TP_TOL)
              fail_(f.label + ': ' + round_(q[1], 2) + ' ha of foliar spraying on the ' + q[0].toLowerCase() + ' part is more than is left of its round (' + round_(pt.foliar.room_ha, 2) + ' ha).', 'VALIDATION');
          });
          if (pluckAll >= TP_TOL) {
            if (!tf || !tf.pluck) fail_(f.label + ' has no area to pluck.', 'VALIDATION');
            if (pluckAll > tf.pluck.room_ha + TP_TOL) fail_(f.label + ': ' + round_(pluckAll, 2) + ' ha of plucking is more than is left of its round (' + round_(tf.pluck.room_ha, 2) + ' ha).', 'VALIDATION');
          }
          const fp = f.parts;
          forced = (fp.Drone && droneAll > fp.Drone.left_ha + TP_TOL) || (fp.Manual && man > fp.Manual.left_ha + TP_TOL) || false; // beyond what the month's first round has left: marked as added by force
          if (droneAll + man + pluckAll < TP_TOL) fail_(f.label + ': choose the hectares.', 'VALIDATION');
        }
        const check = function (part, ha) {
          if (ha < TP_TOL) return;
          const pt = f.parts[part];
          if (!pt) fail_(f.label + ' has no ' + part.toLowerCase() + ' part.', 'VALIDATION');
          if (ha > pt.ha + TP_TOL) fail_(f.label + ': ' + round_(ha, 2) + ' ha is more than its ' + part.toLowerCase() + ' area (' + pt.ha + ' ha).', 'VALIDATION');
          const room = pt.left_ha; // (the plucked level is only a guide: more can be planned up to what is left to spray)
          if (!forced && ha > room + TP_TOL) fail_(f.label + ': only ' + room + ' ha of the ' + part.toLowerCase() + ' part are left to spray this month.', 'VALIDATION');
        };
        if (!tableForm) {
          check('Drone', am + pm);
          check('Manual', man);
          if (am + pm + man < TP_TOL) fail_(f.label + ': choose the hectares.', 'VALIDATION');
        }
        if (!clean[f.field_id]) order.push(f.field_id);
        clean[f.field_id] = { f: f, am: am, pm: pm, man: man, forced: forced, drone: droneAll, pluck: pluckAll, table: tableForm };
      });

      // the table form gives one drone figure per field: make the Morning and Evening blocks (one division's fields together)
      const forBlocks = order
        .filter(function (id) {
          return clean[id].table && clean[id].drone >= TP_TOL;
        })
        .map(function (id) {
          const f = clean[id].f;
          return { id: id, div: f.division_id, divSeq: f.division_seq || 0, seq: f.seq || 0, ha: clean[id].drone };
        });
      if (forBlocks.length) {
        const bm = Number(params.foliar_block_max_ha) || 4.5,
          fill = Math.min(Number(params.foliar_morning_fill_ha) || 4, bm);
        const made = tpAssignBlocks_(forBlocks, fill, bm);
        forBlocks.forEach(function (it) {
          clean[it.id].am = made[it.id].am;
          clean[it.id].pm = made[it.id].pm;
        });
      }

      // ---- work on a copy of the stamps; nothing is written until every limit is checked
      const rows = dbAll_(SHEETS.STAMPS);
      const work = rows.map(function (s) {
        return Object.assign({}, s);
      });
      const patches = {};
      const upd = function (s, patch) {
        Object.assign(s, patch);
        patches[s._row] = Object.assign(patches[s._row] || {}, patch);
      };
      const byStamp = {};
      work.forEach(function (s) {
        byStamp[s.stamp_id] = s;
      });
      const active = function (s) {
        return s.status === 'Active';
      };
      // 1. put back what the earlier plan of the SD changed (a default stamp that was MOVED away comes back only if it still fits on this day, see 3b: other stamps may have moved in since)
      const comeBack = [];
      work
        .filter(function (s) {
          return active(s) && s.date === tomorrow && tpSdStamp_(s);
        })
        .forEach(function (s) {
          const tid = String(s.template_id);
          const grab = function (key) {
            const m = new RegExp(';' + key + '=([^;]*)').exec(tid);
            return m && m[1] ? m[1].split(',') : [];
          };
          grab('c').forEach(function (x) {
            const q = x.split(':'),
              st = byStamp[q[0]];
            if (!st || !byId[st.field_id] || !(active(st) || (st.status === 'Voided' && String(st.moved_by).indexOf('auto:') === 0))) return;
            upd(st, { ha: round_((active(st) ? Number(st.ha) || 0 : 0) + (Number(q[1]) || 0), 3), status: 'Active', moved_by: active(st) ? st.moved_by : '' });
          });
          grab('m').forEach(function (x) {
            const q = x.split(':'),
              st = byStamp[q[0]];
            if (!st || !active(st) || String(st.moved_by).indexOf('auto:') !== 0) return;
            comeBack.push({ st: st, half: q[1] });
          });
          upd(s, { status: 'Voided', moved_by: by, moved_at: now });
        });
      // 2. cut the default stamps of every planned drone part
      const cuts = [];
      order.forEach(function (id) {
        let left = clean[id].am + clean[id].pm;
        if (left < TP_TOL) return;
        work
          .filter(function (s) {
            return active(s) && s.part === 'Drone' && s.field_id === id && s.month === t.month && !tpSdStamp_(s) && s.date >= tomorrow;
          })
          .sort(function (a, b) {
            return (a.date === tomorrow ? 0 : 1) - (b.date === tomorrow ? 0 : 1) || (a.date < b.date ? -1 : a.date > b.date ? 1 : a.half < b.half ? -1 : 1);
          })
          .forEach(function (s) {
            if (left < 1e-9) return;
            const have = Number(s.ha) || 0,
              cut = Math.min(have, left);
            left = round_(left - cut, 3);
            const rest = round_(have - cut, 3);
            if (rest < TP_TOL) {
              cuts.push(s.stamp_id + ':' + round_(have, 3)); // the stamp comes back whole
              upd(s, { ha: 0, status: 'Voided', moved_by: 'auto: cut by the SD plan of ' + tomorrow, moved_at: now });
            } else {
              cuts.push(s.stamp_id + ':' + round_(cut, 3));
              upd(s, { ha: rest });
            }
          });
      });
      // 3. the loads, with the new SD blocks in
      const blockMax = Number(params.foliar_block_max_ha) || 4.5,
        dayMax = Number(params.foliar_day_max_ha) || 9,
        horizon = planHorizon_(today);
      const L = {},
        D = {};
      const addLoad = function (date, half, ha) {
        L[date + ' ' + half] = round_((L[date + ' ' + half] || 0) + ha, 3);
        D[date] = round_((D[date] || 0) + ha, 3);
      };
      work.forEach(function (s) {
        if (active(s) && s.date >= today && s.date <= horizon) addLoad(s.date, s.half, Number(s.ha) || 0);
      });
      order.forEach(function (id) {
        if (clean[id].am >= TP_TOL) addLoad(tomorrow, 'AM', clean[id].am);
        if (clean[id].pm >= TP_TOL) addLoad(tomorrow, 'PM', clean[id].pm);
      });
      // 3b. the default stamps the earlier plan moved away: back to this day when they fit (block and day limit), else they stay where they were moved to (nothing is lost, and a CLEAR / a plan
      //     without drone work can never be refused because of them)
      comeBack.forEach(function (b) {
        const ha = Number(b.st.ha) || 0;
        if ((L[tomorrow + ' ' + b.half] || 0) + ha > blockMax + 1e-9 || (D[tomorrow] || 0) + ha > dayMax + 1e-9) return;
        const from = b.st.date + ' ' + b.st.half;
        L[from] = round_((L[from] || 0) - ha, 3);
        D[b.st.date] = round_((D[b.st.date] || 0) - ha, 3);
        addLoad(tomorrow, b.half, ha);
        upd(b.st, { date: tomorrow, half: b.half, month: t.month, moved_by: '', moved_at: '' });
      });
      // 4. every other default stamp of tomorrow moves to the next day with room (this month); one that finds none stays
      const moves = [];
      let stays = 0;
      const monthEnd = t.month + '-' + padNum_(monthDays_(t.month), 2);
      const anyDrone = order.some(function (id) {
        return clean[id].am + clean[id].pm >= TP_TOL;
      });
      work
        .filter(function (s) {
          return anyDrone && active(s) && s.part === 'Drone' && s.date === tomorrow && !tpSdStamp_(s); // (a plan with no drone ha leaves the default plan alone)
        })
        .sort(function (a, b) {
          return a.half < b.half ? -1 : 1;
        })
        .forEach(function (s) {
          const ha = Number(s.ha) || 0;
          let to = '';
          for (let d = addDays_(tomorrow, 1); d <= monthEnd && !to; d = addDays_(d, 1)) {
            if ((L[d + ' ' + s.half] || 0) + ha <= blockMax + 1e-9 && (D[d] || 0) + ha <= dayMax + 1e-9) to = d;
          }
          if (!to) {
            stays++;
            return;
          }
          L[tomorrow + ' ' + s.half] = round_(L[tomorrow + ' ' + s.half] - ha, 3);
          D[tomorrow] = round_(D[tomorrow] - ha, 3);
          addLoad(to, s.half, ha);
          moves.push(s.stamp_id + ':' + s.half);
          upd(s, { date: to, month: monthKey_(to), moved_by: 'auto: SD planned other fields on ' + tomorrow, moved_at: now });
        });
      // 5. the limits (with the plan tolerance TP_TOL = 0.05 ha, like every other plan figure: a field split between the blocks never leaves a piece under 0.05 ha, which can push a block that
      //    is exactly full over by a few square metres): what the SD's PLAN holds in the morning, in the evening and in the day. A default stamp of the calendar that found no day to move to (stays) is NOT counted: it is the
      //    calendar's own leftover, and the SD must never be refused a valid plan because of it (found by the operations simulation, tests/ops-sim.js).
      const sdAm = round_(order.reduce(function (n, id) { return n + clean[id].am; }, 0), 3),
        sdPm = round_(order.reduce(function (n, id) { return n + clean[id].pm; }, 0), 3);
      if (sdAm > blockMax + TP_TOL) fail_('The morning would hold ' + round_(sdAm, 2) + ' ha; a block holds at most ' + blockMax + ' ha.', 'VALIDATION');
      if (sdPm > blockMax + TP_TOL) fail_('The evening would hold ' + round_(sdPm, 2) + ' ha; a block holds at most ' + blockMax + ' ha.', 'VALIDATION');
      if (sdAm + sdPm > dayMax + TP_TOL) fail_('The day would hold ' + round_(sdAm + sdPm, 2) + ' ha; the drones can spray at most ' + dayMax + ' ha in a day.', 'VALIDATION');
      // 6. write
      Object.keys(patches).forEach(function (row) {
        dbUpdate_(SHEETS.STAMPS, Number(row), patches[row]);
      });
      const add = [];
      order.forEach(function (id) {
        const x = clean[id];
        [
          ['AM', x.am],
          ['PM', x.pm]
        ].forEach(function (h) {
          if (h[1] < TP_TOL) return;
          add.push({
            stamp_id: newId_('STM'),
            month: t.month,
            field_id: id,
            part: 'Drone',
            ha: h[1],
            date: tomorrow,
            half: h[0],
            orig_date: tomorrow,
            orig_half: h[0],
            template_id: 'SD:' + tomorrow + (x.forced ? ':F' : ''),
            status: 'Active',
            moved_by: by,
            moved_at: now,
            created_at: now
          });
        });
      });
      if (add.length) {
        add[0].template_id += (cuts.length ? ';c=' + cuts.join(',') : '') + (moves.length ? ';m=' + moves.join(',') : '');
        dbAppend_(SHEETS.STAMPS, add);
      }
      dbAll_(SHEETS.MANUAL_PLAN).forEach(function (m) {
        if (m.status === 'Active' && m.date === tomorrow) dbUpdate_(SHEETS.MANUAL_PLAN, m._row, { status: 'Voided' });
      });
      const manual = order
        .filter(function (id) {
          return clean[id].man >= TP_TOL;
        })
        .map(function (id) {
          return { plan_id: newId_('MPL'), date: tomorrow, field_id: id, ha: clean[id].man, status: 'Active', created_by: by, created_at: now };
        });
      if (manual.length) dbAppend_(SHEETS.MANUAL_PLAN, manual);
      dbAll_(SHEETS.PLUCK_PLAN).forEach(function (m) {
        if (m.status === 'Active' && m.date === tomorrow) dbUpdate_(SHEETS.PLUCK_PLAN, m._row, { status: 'Voided' });
      });
      const pluck = [];
      order.forEach(function (id) {
        if (clean[id].pluck >= TP_TOL) pluck.push({ plan_id: newId_('PPL'), date: tomorrow, field_id: id, part: 'Field', ha: clean[id].pluck, status: 'Active', created_by: by, created_at: now });
      });
      if (pluck.length) dbAppend_(SHEETS.PLUCK_PLAN, pluck);
      audit_(by, 'FOLIAR_TOMORROW_SAVE', 'foliar_stamp', tomorrow, {
        pluck_ha: round_(order.reduce(function (n, id) { return n + (clean[id].pluck || 0); }, 0), 2),
        fields: order.length,
        drone_ha: round_(order.reduce(function (n, id) { return n + clean[id].am + clean[id].pm; }, 0), 2),
        manual_ha: round_(order.reduce(function (n, id) { return n + clean[id].man; }, 0), 2),
        moved: moves.length,
        stayed: stays
      });
      // the fields a person planned by hand: p.hand = their ids (kept only while the field is still in the plan); without p.hand the flags stay as they were, minus fields that left the plan
      const wasHand = tpHand_(tomorrow);
      const handIds = (Array.isArray(p.hand) ? p.hand.map(String) : Object.keys(wasHand)).filter(function (id, i, a) {
        return order.indexOf(id) >= 0 && a.indexOf(id) === i;
      });
      tpSetHand_(tomorrow, handIds, by, now);
      return { saved: add.length + manual.length + pluck.length, fields: order.length, tomorrow: tomorrow, moved: moves.length, stayed: stays, hand: handIds.length };
    });
  });
}

/** The manual spraying the SD planned for a day (the Manual spray entry shows it at the top): the fields of the account with the planned ha and what was already sprayed by hand that day. */
function api_manualPlanToday(token, date) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.manual']);
    const today = todayStr_();
    date = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? String(date) : today;
    const idx = fieldIndex_();
    const done = {};
    dbAll_(SHEETS.SPRAY).forEach(function (l) {
      if (l.status === 'Active' && l.method === 'Manual' && l.date === date) done[l.field_id] = (done[l.field_id] || 0) + (Number(l.area_ha) || 0);
    });
    const rows = [];
    dbAll_(SHEETS.MANUAL_PLAN).forEach(function (m) {
      const f = idx[m.field_id];
      if (m.status !== 'Active' || m.date !== date || !f || !inScope_(c, f)) return;
      rows.push({ field_id: f.field_id, code: f.code, label: fieldLabel_(f), division: f.division, seq: f.seq, ha: Number(m.ha) || 0, done_ha: round_(done[f.field_id] || 0, 2) });
    });
    rows.sort(function (a, b) {
      return a.division === b.division ? a.seq - b.seq : a.division < b.division ? -1 : 1;
    });
    return { date: date, rows: rows };
  });
}

/** What was really sprayed on a day, for the picture the SD shares: drone ha per field in the morning and evening block, manual ha per field. */
function api_dayFoliar(token, date) {
  return wrap_(function () {
    authz_(token, ['foliar.tomorrow']);
    const today = todayStr_();
    date = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) && String(date) <= today ? String(date) : today;
    const idx = fieldIndex_();
    const ev = {};
    dbAll_(SHEETS.SPRAY_EVENTS).forEach(function (e) {
      if (e.status === 'Active' && e.date === date) ev[e.event_id] = e;
    });
    const out = { date: date, am: {}, pm: {}, man: {} };
    dbAll_(SHEETS.SPRAY).forEach(function (l) {
      if (l.status !== 'Active' || l.date !== date) return;
      const f = idx[l.field_id],
        ha = Number(l.area_ha) || 0;
      if (!f || ha <= 0) return;
      let bucket = out.man;
      if (l.method === 'Drone' && !isByManual_(l)) {
        const e = ev[l.event_id] || {}; // (a drone field sprayed by the manual crew is shown with the manual spraying)
        const morning = e.block ? e.block === 'Morning' : String(l.start_time || e.start_time || '') < '12:00';
        bucket = morning ? out.am : out.pm;
      }
      const b = bucket[f.field_id] || (bucket[f.field_id] = { field_id: f.field_id, abbr: divAbbr_(f.division), code: f.code, ha: 0 });
      b.ha = round_(b.ha + ha, 2);
    });
    const list = function (m) {
      return Object.keys(m).map(function (k) {
        return m[k];
      });
    };
    return { date: date, am: list(out.am), pm: list(out.pm), man: list(out.man) };
  });
}

// =====================================================================================================================================================================================
// THE PLANNING TABLE (the SD's Tomorrow's plan): every field with, for each part (Drone / Manual), how far its plucking and its foliar spraying have got this month, as a running % over the rounds
// (350 = the 4th round, half done). The SD picks hectares for tomorrow from it; a bar can only be moved to the end of the round it is in.
// =====================================================================================================================================================================================

/** Rounds done and the room left in the current round, from a running total of ha over a part of `ext` ha (a round that is within the tolerance of its end counts as done). */
function tpBand_(cumHa, ext) {
  const k = Math.floor((cumHa + TP_TOL) / ext);
  return { rounds: k, room_ha: round_(Math.max(0, (k + 1) * ext - Math.max(cumHa, k * ext)), 3) };
}

/** ROUND 0: when half or more of the round that was open at the month's start was already done (carry % >= 50) that round belongs to last month (round 0) and is only finished here. When it is
 *  complete the next round (round 1) starts again from 0%: the 100 of round 0 are taken off the running total and the carry-over no longer counts. Returns {cum, carry} in ha. */
function tpShiftRound0_(cum, carry, ext) {
  if (carry > 0 && round_((carry / ext) * 100, 1) >= 50 && cum >= ext - TP_TOL) return { cum: Math.max(0, cum - ext), carry: 0 };
  return { cum: cum, carry: carry };
}

/** The plucking of one FIELD this month as a running %: the field's rounds are worked out from every record (buildRounds_); the round that was OPEN at the start of the month is the carry-over (its ha done
 *  before the month count first: ROUND 0, a % below 100), then the ha plucked in the month are added, so the % counts on through the rounds. `recs` = the field's active plucking rows up to today. */
function tpPluckField_(recs, f, today, monthStart, resetDays) {
  // PLUCKING IS PLANNED ON THE FIELD (nobody plucks 'the drone part' or 'the manual part'): every record of the field counts, against the whole area of the field
  const ext = Number(f.area_ha) || 0;
  if (!(ext > 0)) return null;
  const rounds = buildRounds_(recs, ext, resetDays);
  let carry = 0,
    post = 0;
  rounds.forEach(function (rd, i) {
    let pre = 0,
      ps = 0;
    rd.records.forEach(function (r) {
      if (r.date < monthStart) pre += Number(r.area_ha) || 0;
      else ps += Number(r.area_ha) || 0;
    });
    post += ps;
    if (pre <= 0 || (rd.complete && rd.end < monthStart)) return; // nothing before the month, or finished before it
    const last = i === rounds.length - 1;
    if (ps > 0 || (last && !rd.expired && !(resetDays > 0 && daysBetween_(rd.last, today) > resetDays))) carry = pre;
  });
  const sh = tpShiftRound0_(carry + post, carry, ext);
  carry = sh.carry;
  const cum = sh.cum,
    b = tpBand_(cum, ext),
    latest = rounds.length ? rounds[rounds.length - 1] : null;
  return {
    ha: round_(ext, 3),
    done_ha: round_(cum, 3),
    pct: round_((cum / ext) * 100, 1),
    carry_pct: round_((carry / ext) * 100, 1), // the part of the % that was already done when the month began (round 0)
    rounds: b.rounds,
    room_ha: b.room_ha,
    latest_start: latest ? latest.start : '',
    open_ha: latest && !latest.complete ? round_(Math.max(0, ext - latest.done_ha), 3) : 0, // ha left in the field's latest round when it is unfinished, however old it is (the carry-over of the % can drop a stale round; this does not)
    latest_by: latest ? { Drone: latest.by.Drone, Manual: latest.by.Manual } : { Drone: 0, Manual: 0 }, // the ha each side (drone / manual part) covered in the latest round: the foliar of that side cannot pass it
    days_since: latest ? daysBetween_(latest.start, today) : null,
    last_date: latest ? latest.last : '', // the last day anything was plucked in the latest round (Operation monitoring)
    latest_complete: latest ? !!latest.complete : false
  };
}
/** The foliar spraying of one part this month as a running %, over as many rounds as were sprayed. Like the plucking, what a round left unfinished at the end of last month is carried in (the
 *  ha sprayed last month beyond whole rounds of the part), then the month's own ha are added. `rows` = the part's active spray lines (date, ha). */
function tpFoliarPart_(rows, ext, month, resetDays, today) {
  if (!(ext > 0)) return null;
  // THE SAME ROUNDS AS THE ENTRY SHEETS (buildRounds_): a round of the part is the run of spraying that began it, open until its ha are covered or it waited more than resetDays. What the round
  // that is STILL OPEN at the start of the month had done before it is the carry-over (round 0). (It used to be "last month's ha beyond whole rounds", which counted the ha that finished the
  // month-before's round as the start of a new one: the plan then offered a whole round on a part whose entry sheet still had a few ha left of the old round. Found by tests/ops-sim.js.)
  const monthStart = month + '-01',
    recs = [];
  // (a line that is bigger than what is left of its round, which the entry sheets never allow but a part that was made smaller later can hold, goes on into the next round)
  let curDone = 0,
    curLast = '';
  (rows || [])
    .slice()
    .sort(function (a, b) {
      return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
    })
    .forEach(function (l) {
      let ha = Number(l.ha) || 0;
      if (curLast && resetDays > 0 && daysBetween_(curLast, l.date) > resetDays) curDone = 0;
      let guard = 0;
      while (ha > 1e-9 && guard++ < 50) {
        const room = Math.max(0, ext - curDone),
          take = room - ha > ROUND_TOL ? ha : Math.min(ha, room);
        recs.push({ date: l.date, area_ha: take > 0 ? take : ha, method: '', entered_at: '' });
        ha -= take > 0 ? take : ha;
        curDone += take;
        if (curDone >= ext - ROUND_TOL - 1e-9) curDone = 0;
      }
      curLast = l.date;
    });
  const rounds = buildRounds_(recs, ext, resetDays);
  let carry = 0,
    post = 0;
  rounds.forEach(function (rd, i) {
    let pre = 0,
      ps = 0;
    rd.records.forEach(function (r) {
      if (r.date < monthStart) pre += Number(r.area_ha) || 0;
      else if (monthKey_(r.date) === month) ps += Number(r.area_ha) || 0;
    });
    post += ps;
    if (pre <= 0 || (rd.complete && rd.end < monthStart)) return; // nothing before the month, or finished before it
    const last = i === rounds.length - 1;
    if (ps > 0 || (last && !rd.expired && !(resetDays > 0 && daysBetween_(rd.last, today) > resetDays))) carry = pre;
  });
  if (carry < TP_TOL) carry = 0;
  const sh = tpShiftRound0_(carry + post, carry, ext);
  carry = sh.carry;
  const cum = sh.cum,
    b = tpBand_(cum, ext);
  return { ha: round_(ext, 3), done_ha: round_(cum, 3), pct: round_((cum / ext) * 100, 1), carry_pct: round_((carry / ext) * 100, 1), rounds: b.rounds, room_ha: b.room_ha };
}
// =====================================================================================================================================================================================
// OPERATION MONITORING (Plucking monitoring / Foliar monitoring): a colour per field. Status codes: 'g' green (on track), 'y' yellow (warning), 'r' red (out of hand), 'n' grey (no foliar round yet).
//   PLUCKING (the whole field, its latest round): started MON.pluck_red_days or more days ago = red; else a round not finished: plucked today or yesterday = yellow (the next day is due),
//     a whole day missed (last plucked 2 or more days ago) = red; else (finished, started fewer than 7 days ago) = green. A field never plucked = grey.
//   FOLIAR (each part, its own rounds, a round starts with its first spraying): a part never sprayed = grey; a round started and not finished = yellow (red when it began more than 30 days ago);
//     else the last COMPLETED round: started more than 30 days ago = red, 30 or fewer = green. A mixed field shows its worst part: red, yellow, grey, green.
// =====================================================================================================================================================================================
const MON = { pluck_red_days: 7, pluck_idle_red: 2, foliar_red_days: 30 };
const MON_RANK_ = { r: 4, y: 3, n: 2, g: 1 };
function monPluck_(pl, today) {
  if (!pl || !pl.latest_start) return { s: 'n', start: '', last: '', days: null, idle: null, complete: false };
  const days = daysBetween_(pl.latest_start, today),
    idle = pl.last_date ? daysBetween_(pl.last_date, today) : days,
    complete = !!pl.latest_complete;
  let s;
  if (days >= MON.pluck_red_days) s = 'r';
  else if (!complete) s = idle >= MON.pluck_idle_red ? 'r' : 'y';
  else s = 'g';
  return { s: s, start: pl.latest_start, last: pl.last_date || '', days: days, idle: idle, complete: complete };
}
/** One foliar part: rows = its active spray lines [{date, ha}] up to today, ext = the part's ha. */
function monFoliarPart_(rows, ext, today, resetDays) {
  const recs = (rows || []).map(function (l) {
    return { date: l.date, area_ha: l.ha, method: '', entered_at: '' };
  });
  if (!recs.length || !(ext > 0)) return { s: 'n', start: '', days: null, open: false };
  const rounds = buildRounds_(recs, ext, resetDays);
  const latest = rounds[rounds.length - 1];
  const done = rounds.filter(function (r) { return r.complete; });
  const lastDone = done.length ? done[done.length - 1] : null;
  if (latest && !latest.complete && !latest.expired) {
    const d = daysBetween_(latest.start, today);
    return { s: d > MON.foliar_red_days ? 'r' : 'y', start: latest.start, days: d, open: true };
  }
  if (lastDone) {
    const d = daysBetween_(lastDone.start, today);
    return { s: d > MON.foliar_red_days ? 'r' : 'g', start: lastDone.start, days: d, open: false };
  }
  return { s: 'r', start: latest ? latest.start : '', days: latest ? daysBetween_(latest.start, today) : null, open: false }; // started long ago, never finished
}
function monWorst_(list) {
  return list.reduce(function (w, s) {
    return (MON_RANK_[s] || 0) > (MON_RANK_[w] || 0) ? s : w;
  }, 'g');
}

/** Every active, fully set up field with the table figures (see above). */
function tpTable_(today, params) {
  const tomorrow = addDays_(today, 1),
    month = monthKey_(tomorrow),
    monthStart = month + '-01';
  const idx = fieldIndex_(),
    reset = resetDays_('pluck', params),
    sprayReset = resetDays_('spray', params);
  const leaf = {};
  dbAll_(SHEETS.LEAF).forEach(function (r) {
    const ha = Number(r.area_ha) || 0;
    if (r.status !== 'Active' || r.date > today || ha <= 0) return;
    (leaf[r.field_id] = leaf[r.field_id] || []).push({ date: r.date, method: r.method, area_ha: ha, entered_at: r.entered_at });
  });
  const spray = { Drone: {}, Manual: {} };
  dbAll_(SHEETS.SPRAY).forEach(function (l) {
    const ha = Number(l.area_ha) || 0;
    if (l.status !== 'Active' || l.date > today || ha <= 0 || !spray[l.method]) return;
    (spray[l.method][l.field_id] = spray[l.method][l.field_id] || []).push({ date: l.date, ha: ha });
  });
  const out = [];
  Object.keys(idx).forEach(function (id) {
    const f = idx[id];
    if (!f.active || !fieldComplete_(f)) return;
    const parts = {},
      monParts = {};
    ['Drone', 'Manual'].forEach(function (m) {
      const ext = partExt_(f, m);
      if (!(ext > 0)) return;
      parts[m] = { ha: round_(ext, 3), foliar: tpFoliarPart_(spray[m][id], ext, month, sprayReset, today) };
      monParts[m] = monFoliarPart_(spray[m][id], ext, today, sprayReset);
    });
    const pluckX = tpPluckField_(leaf[id] || [], f, today, monthStart, reset),
      monP = monPluck_(pluckX, today);
    out.push({
      field_id: id,
      code: f.code,
      label: fieldLabel_(f),
      division_id: f.division_id,
      division: f.division,
      abbr: divAbbr_(f.division),
      division_seq: f.division_seq,
      seq: f.seq,
      area_ha: Number(f.area_ha) || 0,
      method: f.method,
      pluck: pluckX,
      parts: parts,
      mon: { pluck: monP, foliar: { s: monWorst_(Object.keys(monParts).map(function (k) { return monParts[k].s; })), parts: monParts } } // the colours of Operation monitoring
    });
  });
  out.sort(function (a, b) {
    return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
  });
  return { tomorrow: tomorrow, month: month, month_start: monthStart, fields: out };
}

/** The Morning and Evening blocks of the day's drone ha, with the fields of one division kept together (the divisions lie in different places: fewer journeys). items = [{id, div, divSeq, seq, ha}]. A
 *  division goes whole into the Morning block when it fits, else whole into the Evening block, else it is split field by field (a field is split only when it must be). Returns {id: {am, pm}}. */
/** The ideal block is `target` ha (4: morning and evening alike); only when the day does not fit into two such blocks are the blocks filled up to `blockMax` (4.5), the most a block may hold. */
function tpAssignBlocks_(items, target, blockMax) {
  blockMax = Math.max(blockMax || target, target);
  let r = tpAssignCap_(items, target);
  if (r.am > target + 1e-9 || r.pm > target + 1e-9) r = tpAssignCap_(items, blockMax);
  return r.out;
}
function tpAssignCap_(items, blockMax) {
  const by = {},
    divs = [];
  items.forEach(function (i) {
    let d = by[i.div];
    if (!d) {
      d = by[i.div] = { seq: i.divSeq, total: 0, items: [] };
      divs.push(d);
    }
    d.total += i.ha;
    d.items.push(i);
  });
  divs.sort(function (a, b) {
    return b.total - a.total || a.seq - b.seq;
  });
  const out = {};
  let am = 0,
    pm = 0;
  divs.forEach(function (d) {
    d.items.sort(function (a, b) {
      return a.seq - b.seq;
    });
    if (am + d.total <= blockMax + 1e-9) {
      d.items.forEach(function (i) {
        out[i.id] = { am: round_(i.ha, 3), pm: 0 };
      });
      am += d.total;
    } else if (pm + d.total <= blockMax + 1e-9) {
      d.items.forEach(function (i) {
        out[i.id] = { am: 0, pm: round_(i.ha, 3) };
      });
      pm += d.total;
    } else {
      d.items.forEach(function (i) {
        let toAm = Math.max(0, Math.min(i.ha, blockMax - am));
        // never a piece below the smallest plannable piece (TP_TOL): it would be dropped when the plan is saved and the field would lose those hectares
        if (i.ha - toAm > TP_TOL / 1000 && i.ha - toAm < TP_TOL) toAm = Math.max(0, i.ha - TP_TOL);
        if (toAm > 0 && toAm < TP_TOL) toAm = 0;
        out[i.id] = { am: round_(toAm, 3), pm: round_(i.ha - toAm, 3) };
        am += toAm;
        pm += i.ha - toAm;
      });
    }
  });
  return { out: out, am: am, pm: pm };
}

/** What the SD has saved for tomorrow, one row per field: drone ha (and its Morning / Evening share), manual foliar ha, plucking ha of each part. */
function tpSavedPlan_(tomorrow) {
  const rows = {};
  const row = function (id) {
    return rows[id] || (rows[id] = { field_id: id, drone_ha: 0, am_ha: 0, pm_ha: 0, man_ha: 0, pluck_ha: 0, forced: false });
  };
  dbAll_(SHEETS.STAMPS).forEach(function (s) {
    if (s.status !== 'Active' || s.date !== tomorrow || !tpSdStamp_(s) || s.part !== 'Drone') return;
    const r = row(s.field_id),
      ha = Number(s.ha) || 0;
    r[s.half === 'AM' ? 'am_ha' : 'pm_ha'] = round_(r[s.half === 'AM' ? 'am_ha' : 'pm_ha'] + ha, 3);
    r.drone_ha = round_(r.drone_ha + ha, 3);
    if (tpForced_(s)) r.forced = true;
  });
  dbAll_(SHEETS.MANUAL_PLAN).forEach(function (m) {
    if (m.status === 'Active' && m.date === tomorrow) row(m.field_id).man_ha = round_(row(m.field_id).man_ha + (Number(m.ha) || 0), 3);
  });
  dbAll_(SHEETS.PLUCK_PLAN).forEach(function (m) {
    if (m.status !== 'Active' || m.date !== tomorrow) return;
    const r = row(m.field_id); // (plucking is one figure per field; rows of the first version had a part, they add up)
    r.pluck_ha = round_(r.pluck_ha + (Number(m.ha) || 0), 3);
  });
  return Object.keys(rows).map(function (k) {
    return rows[k];
  });
}

/** The fields a person planned by hand for the day: {field_id: true}. */
function tpHand_(tomorrow) {
  const out = {};
  dbAll_(SHEETS.HAND_PLAN).forEach(function (r) {
    if (r.status === 'Active' && r.date === tomorrow) out[r.field_id] = true;
  });
  return out;
}
/** Make the hand-planned fields of the day exactly `ids` (the earlier flags are voided). Call inside the lock. */
function tpSetHand_(tomorrow, ids, by, now) {
  dbAll_(SHEETS.HAND_PLAN).forEach(function (r) {
    if (r.status === 'Active' && r.date === tomorrow) dbUpdate_(SHEETS.HAND_PLAN, r._row, { status: 'Voided' });
  });
  const add = ids.map(function (id) {
    return { hand_id: newId_('HND'), date: tomorrow, field_id: id, status: 'Active', created_by: by, created_at: now };
  });
  if (add.length) dbAppend_(SHEETS.HAND_PLAN, add);
}

/** The planning table for the SD: divisions (the SD's own first) with their fields and the figures of tpTable_, and the plan saved so far. */
function api_tomorrowTable(token, day) {
  return wrap_(function () {
    return tpTableData_(authz_(token, ['foliar.tomorrow']), false, day);
  });
}
/** The table of api_tomorrowTable for the context c; limited = only the fields of the account (the read-only monitors of the Field Officer). */
function tpTableData_(c, limited, day, asOf) {
  {
    settleSafe_();
    const today = todayStr_(),
      params = getParams_(today);
    // asOf = a SNAPSHOT DAY (Operation monitoring): the figures as they stood at the end of that day, today's entries included (so a round started yesterday is 1 day old, one started today 0 days).
    // Without it the table is the one for the planned day D, as it stood at the end of D - 1.
    const snap = asOf && /^\d{4}-\d{2}-\d{2}$/.test(String(asOf)) ? opSnapDay_(today, asOf) : '';
    const t = tpTable_(snap || addDays_(tpPlanDay_(today, day, false), -1), params);
    ensureMonth_(t.month, today);
    const planning = !snap || snap === today; // (a past day is only looked at: nothing can be planned from it)
    const hand = planning ? tpHand_(t.tomorrow) : {};
    const own = userDivisions_(c.user) || [];
    const idx = limited ? fieldIndex_() : null,
      mine = {};
    if (limited) t.fields = t.fields.filter(function (f) {
      const raw = idx[f.field_id];
      return raw && (mine[f.field_id] = inScope_(c, raw));
    });
    const divs = {},
      order = [];
    t.fields.forEach(function (f) {
      let d = divs[f.division_id];
      if (!d) {
        d = divs[f.division_id] = { division_id: f.division_id, name: f.division, abbr: f.abbr, seq: f.division_seq, own: own.indexOf(f.division_id) >= 0, fields: [] };
        order.push(d);
      }
      d.fields.push(f);
    });
    order.sort(function (a, b) {
      return a.own !== b.own ? (a.own ? -1 : 1) : a.seq - b.seq;
    });
    return {
      today: today,
      tomorrow: t.tomorrow,
      month: t.month,
      limits: { fill: Math.min(Number(params.foliar_morning_fill_ha) || 4, Number(params.foliar_block_max_ha) || 4.5), block_max: Number(params.foliar_block_max_ha) || 4.5, day_max: Number(params.foliar_day_max_ha) || 9 },
      can_plan: !limited && planning,
      snapshot: snap || '',
      divisions: order,
      plan: (planning ? tpSavedPlan_(t.tomorrow) : [])
        .filter(function (r) {
          return !limited || mine[r.field_id];
        })
        .map(function (r) {
          r.hand = !!hand[r.field_id]; // planned by a person (Operation monitoring popup or Save field): the system plan leaves it alone
          return r;
        })
    };
  }
}
/** One field planned by hand (the Operation monitoring popup): the field is put into tomorrow's SAVED plan at once, marked as hand-planned; nothing else in the plan changes. Zero ha = take the field out. */
function api_saveTomorrowField(token, p) {
  p = p || {};
  const pre = wrap_(function () {
    authz_(token, ['foliar.tomorrow']);
    const today = todayStr_(),
      tomorrow = tpPlanDay_(today, p.tomorrow, true);
    const id = String(p.field_id || '');
    if (!fieldIndex_()[id]) fail_('This is not a field that can be planned.', 'VALIDATION');
    const picks = [],
      hand = [];
    const handNow = tpHand_(tomorrow);
    tpSavedPlan_(tomorrow).forEach(function (r) {
      if (r.field_id === id) return;
      picks.push({ field_id: r.field_id, drone_ha: r.drone_ha, man_ha: r.man_ha, pluck_ha: r.pluck_ha });
      if (handNow[r.field_id]) hand.push(r.field_id);
    });
    const d = Number(p.drone_ha) || 0,
      m = Number(p.man_ha) || 0,
      pl = Number(p.pluck_ha) || 0;
    if (d + m + pl >= TP_TOL) {
      picks.push({ field_id: id, drone_ha: d, man_ha: m, pluck_ha: pl });
      hand.push(id);
    }
    return { tomorrow: tomorrow, picks: picks, hand: hand };
  });
  if (!pre.ok) return pre;
  return api_saveTomorrowPlan(token, pre.data);
}
/** CLEAR PLAN: tomorrow's saved plan is emptied, the hand-planned flags too (what was planned on the monitoring tabs goes as well). */
function api_clearTomorrowPlan(token, day) {
  const r = api_saveTomorrowPlan(token, { tomorrow: tpPlanDay_(todayStr_(), day, false), picks: [], hand: [] });
  return r;
}
/** Operation monitoring (Plucking / Foliar): the same figures as the planning table, each field with its colours (mon). */
function api_opMonitor(token, day) {
  return wrap_(function () {
    const c = authz_(token, ['foliar.tomorrow', 'monitor.status']);
    // `day` = the day to look at: today (default) or any day in the past, never ahead. Today the planners (SD, Admin) may plan tomorrow from it; a past day is only looked at.
    return tpTableData_(c, !hasTask_(c, 'foliar.tomorrow'), '', opSnapDay_(todayStr_(), day)); // the planners get the whole estate; the Field Officer the fields of the own divisions, to look at (can_plan = false)
  });
}
/** The snapshot day of Operation monitoring: the day asked for, never after today, never more than a year back. */
function opSnapDay_(today, req) {
  const r = String(req || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r) || r > today) return today;
  const min = addDays_(today, -366);
  return r < min ? min : r;
}

/** Tomorrow's saved plan for the people who carry it out, only their own part: AFOs their plucking, Field Officers the foliar spraying and the plucking of their divisions, pilots the drone blocks. */
function api_tomorrowView(token) {
  return wrap_(function () {
    const c = authz_(token, ['plan.view']);
    const today = todayStr_(),
      tomorrow = addDays_(today, 1),
      idx = fieldIndex_();
    const has = function (t) {
      return c.isAdmin || hasTask_(c, t);
    };
    const show = { drone: has('foliar.drone') || has('foliar.manual'), manual: has('foliar.manual'), pluck: has('pluck.entry') || has('foliar.manual') };
    const rows = [];
    tpSavedPlan_(tomorrow).forEach(function (r) {
      const f = idx[r.field_id];
      if (!f || !f.active || !inScope_(c, f)) return;
      const o = {
        field_id: f.field_id,
        code: f.code,
        label: fieldLabel_(f),
        division: f.division,
        abbr: divAbbr_(f.division),
        division_seq: f.division_seq,
        seq: f.seq,
        drone_ha: show.drone ? r.drone_ha : 0,
        am_ha: show.drone ? r.am_ha : 0,
        pm_ha: show.drone ? r.pm_ha : 0,
        man_ha: show.manual ? r.man_ha : 0,
        pluck_ha: show.pluck ? r.pluck_ha : 0
      };
      if (o.drone_ha + o.man_ha + o.pluck_ha < TP_TOL) return;
      rows.push(o);
    });
    rows.sort(function (a, b) {
      return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
    });
    return { today: today, tomorrow: tomorrow, show: show, rows: rows, planned: rows.length > 0 };
  });
}

/** TODAY'S PLAN for the people who carry it out (the plan the SD saved yesterday, now for today), the account's OWN fields and OWN work only: whoever enters plucking (AFOs) sees the plucking,
 *  whoever enters manual spraying (Field Officers) the manual spraying, whoever enters drone spraying (pilots) the drone blocks. The Admin sees everything. Their Home shows it, and the entry sheets
 *  start from it. `planned` is false when the SD saved nothing for the day: then everybody may enter any of their fields. */
function api_todayPlan(token, date) {
  return wrap_(function () {
    const c = authz_(token, ['pluck.entry', 'foliar.manual', 'foliar.drone']);
    const today = isDate_(date) && String(date) <= todayStr_() ? String(date) : todayStr_(), // (the phone asks with its own day, so a saved answer is never taken for another day)
      idx = fieldIndex_();
    const has = function (t) {
      return c.isAdmin || hasTask_(c, t);
    };
    const show = { pluck: has('pluck.entry'), manual: has('foliar.manual'), drone: has('foliar.drone') };
    const rows = [];
    tpSavedPlan_(today).forEach(function (r) {
      const f = idx[r.field_id];
      if (!f || !f.active || !inScope_(c, f)) return;
      const o = {
        field_id: f.field_id,
        code: f.code,
        label: fieldLabel_(f),
        division: f.division,
        abbr: divAbbr_(f.division),
        division_seq: f.division_seq,
        seq: f.seq,
        method: f.method,
        area_ha: f.area_ha,
        pluck_ha: show.pluck ? r.pluck_ha : 0,
        man_ha: show.manual ? r.man_ha : 0,
        drone_ha: show.drone ? r.drone_ha : 0,
        am_ha: show.drone ? r.am_ha : 0,
        pm_ha: show.drone ? r.pm_ha : 0
      };
      if (o.pluck_ha + o.man_ha + o.drone_ha < TP_TOL) return;
      rows.push(o);
    });
    rows.sort(function (a, b) {
      return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
    });
    return { date: today, show: show, rows: rows, planned: rows.length > 0 };
  });
}

// =====================================================================================================================================================================================
// OPERATION MONITORING > TODAY: the plan of the day against what was entered, field by field, in three segments (drone foliar, manual foliar, plucking).
//   grey = planned, nothing entered yet; yellow = entered, but less than the planned ha; green = the planned ha is reached (or passed); red = nothing entered and the clock is past 19:00.
//   Entries made after 19:00 still turn a red field yellow or green. The day is closed at 24:00 (entries are for today only, Records.gs), the next day this screen is the next day's plan.
// =====================================================================================================================================================================================
const MON_TODAY = { late_hour: 19 };
/** The colour of one planned piece of work: planned ha, ha entered so far, late = the clock is past the evening limit. 'n' grey, 'y' yellow, 'g' green, 'r' red. */
function monTodayStatus_(planned, done, late) {
  if (done >= planned - TP_TOL) return 'g';
  if (done > TP_TOL) return 'y';
  return late ? 'r' : 'n';
}

/** What the SD sees for a DAY (default today; the last `sync_grace_days` days before it too: older days are settled and no longer show the plan; task foliar.tomorrow: SD and Admin). Returns {date, today, min_date, past, time, late, limit, segments: {drone, manual, pluck: [items]}}; an item = one planned field of that work:
 *  {field_id, code, label, division, abbr, area_ha, planned, done, s, pct, parts (drone: am_ha, pm_ha), entries: [{ha, by, at, from, to}]}. */
function api_opToday(token, date) {
  return wrap_(function () {
    authz_(token, ['foliar.tomorrow']);
    const realToday = todayStr_(),
      hm = nowIso_().slice(11, 16),
      grace = Math.max(0, Number(getParams_(realToday).sync_grace_days) || 0),
      minDate = addDays_(realToday, -grace); // older days are SETTLED (their drone plan is cut down to what was sprayed, TomorrowSettle.gs): they would only look green, so they are not offered
    let today = isDate_(date) ? String(date) : realToday;
    if (today > realToday) today = realToday;
    if (today < minDate) today = minDate;
    const past = today < realToday,
      late = past || Number(hm.slice(0, 2)) >= MON_TODAY.late_hour, // (a day that is over: nothing entered is red)
      idx = fieldIndex_();
    const seg = { drone: [], manual: [], pluck: [] };
    const done = { drone: {}, manual: {}, pluck: {} },
      lines = { drone: {}, manual: {}, pluck: {} };
    const add = function (k, r, from, to) {
      const ha = Number(r.area_ha) || 0;
      done[k][r.field_id] = round_((done[k][r.field_id] || 0) + ha, 3);
      (lines[k][r.field_id] = lines[k][r.field_id] || []).push({ ha: round_(ha, 3), by: r.entered_by || '', at: String(r.entered_at || '').slice(11, 16), from: from || '', to: to || '' });
    };
    dbAll_(SHEETS.LEAF).forEach(function (r) {
      if (r.status === 'Active' && r.date === today) add('pluck', r, '', '');
    });
    dbAll_(SHEETS.SPRAY).forEach(function (r) {
      if (r.status !== 'Active' || r.date !== today) return;
      if (r.method === 'Drone') add('drone', r, r.start_time, r.end_time);
      else if (r.method === 'Manual') add('manual', r, r.start_time, r.end_time);
    });
    const isPlanned = { drone: {}, manual: {}, pluck: {} };
    const item = function (k, f, plannedHa, am, pm) {
      const d = done[k][f.field_id] || 0;
      return {
        field_id: f.field_id,
        code: f.code,
        label: fieldLabel_(f),
        division: f.division,
        abbr: divAbbr_(f.division),
        division_seq: f.division_seq,
        seq: f.seq,
        area_ha: f.area_ha,
        planned: round_(plannedHa, 3),
        done: round_(d, 3),
        s: plannedHa < TP_TOL ? 'u' : monTodayStatus_(plannedHa, d, late), // 'u' = entered on a field that was NOT planned for this work
        pct: plannedHa < TP_TOL ? 100 : Math.min(100, Math.round((d / plannedHa) * 100)),
        am_ha: am || 0,
        pm_ha: pm || 0,
        entries: lines[k][f.field_id] || []
      };
    };
    tpSavedPlan_(today).forEach(function (r) {
      const f = idx[r.field_id];
      if (!f || !f.active) return;
      [['drone', r.drone_ha], ['manual', r.man_ha], ['pluck', r.pluck_ha]].forEach(function (x) {
        const k = x[0],
          pha = Number(x[1]) || 0;
        if (pha < TP_TOL) return;
        isPlanned[k][f.field_id] = true;
        seg[k].push(item(k, f, pha, k === 'drone' ? r.am_ha : 0, k === 'drone' ? r.pm_ha : 0));
      });
    });
    // ENTRIES ON FIELDS NOT PLANNED FOR THAT WORK are shown too (status 'u'): the work was done, only not as planned
    Object.keys(done).forEach(function (k) {
      Object.keys(done[k]).forEach(function (fid) {
        const f = idx[fid];
        if (!f || !f.active || isPlanned[k][fid] || done[k][fid] < TP_TOL) return;
        seg[k].push(item(k, f, 0, 0, 0));
      });
    });
    Object.keys(seg).forEach(function (k) {
      seg[k].sort(function (a, b) {
        return a.division_seq === b.division_seq ? a.seq - b.seq : a.division_seq - b.division_seq;
      });
    });
    return { date: today, today: realToday, min_date: minDate, past: past, time: hm, late: late, limit: MON_TODAY.late_hour + ':00', segments: seg };
  });
}

// =====================================================================================================================================================================================
// LET THE SYSTEM PLAN (the SD's button): the plan an SD would ideally make for tomorrow. The SD then changes or removes what the workers or the weather do not allow.
// Each part (Drone / Manual) of each field on its own:
//  1. a field PARTLY plucked (a round is open, not expired by the waiting limit) is ALWAYS plucked tomorrow to the end of its round: a round is finished in the fewest days possible;
//  2. a part whose latest plucking round was started 7 days ago or more (counted at tomorrow) starts a new round tomorrow (the whole part);
//  3. foliar: a part plucked and not yet sprayed this month gets its month's foliar round (one round a month is the default); and
//  3b. a foliar round PARTLY done (whatever the round number) is completed first, but only while the field's last plucking is within 2 days (a stale part waits for the next plucking): the rest of the part is planned, never past what that side (drone / manual) covered in the field's latest plucking round (less what was sprayed since that round began);
//  4./5. only the area plucked within the last 2 days is sprayed (never unplucked land, never a part last plucked longer ago); a part with a round already sprayed this month is left to the SD.
// The drone spraying is cut to the day limit (the part plucked longest ago goes first). Fields with no plucking record at all are left to the SD.
// =====================================================================================================================================================================================
const TP_AUTO = { gap_days: 7, fresh_days: 2 };

/** Per field: the date of the last plucking record and the ha plucked in the last `fresh_days` days (counted back from tomorrow, the day of the spraying), plucking being one thing for the whole field;
 *  and per method the ha sprayed in those days. Returns {field_id: {last, pluck_ha, spray: {Drone, Manual}}}. */
function tpRecent_(today, tomorrow) {
  const from = addDays_(tomorrow, -TP_AUTO.fresh_days),
    out = {};
  const slot = function (fid) {
    return out[fid] || (out[fid] = { last: '', pluck_ha: 0, spray: { Drone: 0, Manual: 0 }, lines: { Drone: [], Manual: [] } });
  };
  dbAll_(SHEETS.LEAF).forEach(function (r) {
    const ha = Number(r.area_ha) || 0;
    if (r.status !== 'Active' || r.date > today || ha <= 0) return;
    const s = slot(r.field_id);
    if (r.date > s.last) s.last = r.date;
    if (r.date >= from) s.pluck_ha += ha;
  });
  dbAll_(SHEETS.SPRAY).forEach(function (r) {
    const ha = Number(r.area_ha) || 0;
    if (r.status !== 'Active' || r.date > today || ha <= 0 || (r.method !== 'Drone' && r.method !== 'Manual')) return;
    const sl = slot(r.field_id);
    (sl.lines[r.method] = sl.lines[r.method] || []).push({ date: r.date, ha: ha });
    if (r.date >= from) sl.spray[r.method] += ha;
  });
  return out;
}

function api_tomorrowAuto(token, p) {
  return wrap_(function () {
    authz_(token, ['foliar.tomorrow']);
    settleSafe_();
    const today = todayStr_(),
      params = getParams_(today),
      tomorrow = tpPlanDay_(today, p && p.tomorrow, false),
      asOf = addDays_(tomorrow, -1);
    const t = tpTable_(asOf, params),
      recent = tpRecent_(asOf, tomorrow),
      dayMax = Number(params.foliar_day_max_ha) || 9;
    // FIELDS A PERSON PLANNED BY HAND are never touched: the system skips them and their drone ha count against the day limit. The page sends them (p.hand = [{field_id, drone_ha}]),
    // it knows the unsaved ones too; without it the saved flags are used.
    const keep = {};
    if (p && Array.isArray(p.hand)) {
      p.hand.forEach(function (x) {
        if (x && x.field_id) keep[String(x.field_id)] = Number(x.drone_ha) || 0;
      });
    } else {
      const hn = tpHand_(tomorrow);
      tpSavedPlan_(tomorrow).forEach(function (r) {
        if (hn[r.field_id]) keep[r.field_id] = r.drone_ha;
      });
    }
    const keptDrone = Object.keys(keep).reduce(function (n, k) {
      return n + keep[k];
    }, 0);
    const picks = [],
      skipped = [],
      droneC = [];
    t.fields.forEach(function (f) {
      if (keep[f.field_id] !== undefined) return;
      const p = { field_id: f.field_id, code: f.code, label: f.label, drone_ha: 0, man_ha: 0, pluck_ha: 0, why: [] };
      const rc = recent[f.field_id];
      if (!rc || !rc.last) return; // never plucked: the SD decides
      const idle = daysBetween_(rc.last, tomorrow), // days since the last plucking, at tomorrow
        pl = f.pluck;
      // 1 / 2: plucking (the whole field)
      let pluck = 0;
      const openHa = pl ? Math.max(pl.open_ha || 0, pl.room_ha < f.area_ha - TP_TOL ? pl.room_ha : 0) : 0;
      if (openHa > TP_TOL && openHa < f.area_ha - TP_TOL) { // a partly plucked field is ALWAYS completed, however long ago the round started or the last plucking was
        pluck = Math.min(openHa, pl.room_ha); // (never more than the slider / the save allow: what is left of the round in the running %)
        p.why.push('plucking: round not finished' + (pl.latest_start ? ' (started ' + daysBetween_(pl.latest_start, tomorrow) + ' days ago)' : '') + ', complete it');
      } else if (pl && pl.latest_start && daysBetween_(pl.latest_start, tomorrow) >= TP_AUTO.gap_days) {
        pluck = Math.min(pl.room_ha, f.area_ha);
        p.why.push('plucking: last round started ' + daysBetween_(pl.latest_start, tomorrow) + ' days ago, start the next');
      }
      if (pluck > TP_TOL) p.pluck_ha = round_(pluck, 3);
      // a field is never plucked and sprayed on the same day: plucking comes first, the foliar waits for a day the field is not plucked
      if (p.pluck_ha > TP_TOL) {
        const waits = ['Drone', 'Manual'].some(function (pn) {
          const fo0 = f.parts[pn] && f.parts[pn].foliar;
          return fo0 && fo0.room_ha > TP_TOL;
        });
        if (waits) p.why.push('foliar waits: plucking first, no foliar on a plucking day');
        picks.push(p);
        return;
      }
      // 3 / 4 / 5: foliar of each part, only on what was plucked within the last 2 days and not sprayed yet
      ['Drone', 'Manual'].forEach(function (pn) {
        const part = f.parts[pn],
          fo = part && part.foliar;
        if (!fo) return;
        // the foliar of a side (drone / manual) cannot pass what that side covered in the field's latest plucking round: that extent less what was sprayed since the round began
        const cover = (pl && pl.latest_by && pl.latest_by[pn]) || 0,
          since = rc.lines[pn].reduce(function (n, l) {
            return l.date >= pl.latest_start ? n + l.ha : n;
          }, 0),
          need = Math.min(part.ha, cover) - since;
        if (need <= TP_TOL) return;
        // a foliar round PARTLY done (whatever the round) is completed first, but only while the field's last plucking is fresh; a stale one waits for the next plucking
        const open = fo.room_ha > TP_TOL && fo.room_ha < part.ha - TP_TOL;
        let ha;
        if (open) {
          if (idle > TP_AUTO.fresh_days) return;
          ha = Math.min(fo.room_ha, part.ha, need);
        }
        else {
          if (fo.rounds !== 0 || idle > TP_AUTO.fresh_days || rc.pluck_ha <= TP_TOL) return;
          ha = Math.min(fo.room_ha, part.ha, need, Math.max(0, rc.pluck_ha - rc.spray[pn]));
        }
        if (ha <= TP_TOL) return;
        if (pn === 'Drone') droneC.push({ pick: p, ha: ha, last: rc.last, open: open });
        else {
          p.man_ha = round_(ha, 3);
          p.why.push(open ? 'manual foliar: round not finished, complete it' : 'manual foliar: plucked recently, spray it');
        }
      });
      picks.push(p);
    });
    // the drone spraying within the day limit, the field plucked longest ago first
    droneC.sort(function (a, b) {
      return a.last < b.last ? -1 : a.last > b.last ? 1 : 0;
    });
    let left = Math.max(0, dayMax - keptDrone);
    droneC.forEach(function (c) {
      const ha = Math.min(c.ha, left);
      if (ha > TP_TOL) {
        c.pick.drone_ha = round_(ha, 3);
        c.pick.why.push((c.open ? 'drone foliar: round not finished, complete it' : 'drone foliar: plucked recently, spray it') + (ha < c.ha - TP_TOL ? ' (cut to the day limit)' : ''));
        left -= ha;
      }
      if (c.ha - ha > TP_TOL) skipped.push({ field_id: c.pick.field_id, code: c.pick.code, ha: round_(c.ha - ha, 2), reason: 'drone day limit (' + dayMax + ' ha)' });
    });
    // SAFETY NET: whatever the rules above produced, the plan must be one the SAVE accepts (the same limits as api_saveTomorrowPlan): plucking within what is left of the field's round,
    // foliar within what is left of the part's round, nothing on a part the field does not have. Anything above is cut down to the limit, never sent on to be refused.
    const byId = {};
    t.fields.forEach(function (f) {
      byId[f.field_id] = f;
    });
    picks.forEach(function (p) {
      const f = byId[p.field_id];
      if (!f) return;
      const cut = function (key, room, what) {
        if (p[key] > room + TP_TOL) {
          p.why.push(what + ' cut to ' + round_(room, 2) + ' ha (all that is left)');
          p[key] = room > TP_TOL ? round_(room, 3) : 0;
        }
      };
      cut('pluck_ha', f.pluck ? Math.min(f.pluck.room_ha, f.area_ha) : 0, 'plucking');
      cut('drone_ha', f.parts.Drone && f.parts.Drone.foliar ? f.parts.Drone.foliar.room_ha : 0, 'drone foliar');
      cut('man_ha', f.parts.Manual && f.parts.Manual.foliar ? f.parts.Manual.foliar.room_ha : 0, 'manual foliar');
    });
    const out = picks.filter(function (p) {
      return p.pluck_ha + p.drone_ha + p.man_ha > TP_TOL;
    });
    const sum = function (k) {
      return round_(out.reduce(function (n, p) { return n + p[k]; }, 0), 2);
    };
    return {
      tomorrow: tomorrow,
      picks: out,
      skipped: skipped,
      totals: { fields: out.length, pluck_ha: sum('pluck_ha'), foliar_ha: round_(sum('drone_ha') + sum('man_ha'), 2) },
      rules: TP_AUTO
    };
  });
}

// ---- Users.gs
/** Users (with AFO field assignment), job roles (tasks + field scope), audit log and the Home checklist. */

function activeAdminCount_(users, roles, excludeUserId) {
  return users.filter(function (u) {
    if (!u.active || u.user_id === excludeUserId) return false;
    const r = roles.filter(function (x) {
      return x.role_id === u.role_id;
    })[0];
    return r && r.active && r.is_admin;
  }).length;
}
/** Non-Admin accounts start with the standard password (DEFAULT_PASSWORD) and must change it at first login. Admin accounts get a random one: an Admin can do everything, so a guessable starting password is not acceptable. */
/** Usernames. A person may change their own; entries keep the username of the day they were made, so every earlier username stays on the account (prev_usernames, comma
 *  separated) and nobody else may take it. default_username is the first username the account ever had (empty = never changed): the Admin can put it back. */
const USERNAME_RE = /^[a-z0-9._-]{3,30}$/;
function userPrevNames_(u) {
  return String(u.prev_usernames || '')
    .split(',')
    .map(function (s) {
      return s.trim();
    })
    .filter(function (s) {
      return s;
    });
}
function userDefaultName_(u) {
  return u.default_username || u.username;
}
/** Is this name (a username an entry was made under) one this person has had? */
function ownsName_(user, name) {
  return name === user.username || userPrevNames_(user).indexOf(name) >= 0;
}
function usernameTaken_(users, name, exceptUserId) {
  return users.some(function (u) {
    return u.user_id !== exceptUserId && (u.username === name || userPrevNames_(u).indexOf(name) >= 0);
  });
}
/** Move an account to another username, remembering the one it leaves. */
function renameUser_(user, to) {
  const prev = userPrevNames_(user).filter(function (n) {
    return n !== to;
  });
  if (prev.indexOf(user.username) < 0) prev.push(user.username);
  dbUpdate_(SHEETS.USERS, user._row, {
    username: to,
    default_username: userDefaultName_(user),
    prev_usernames: prev.join(','),
    updated_at: nowIso_()
  });
}

function tempPassword_(isAdminRole) {
  return isAdminRole ? randomString_(12) : DEFAULT_PASSWORD;
}

// ---------------------------------------------------------------- tasks & roles
function api_listTasks(token) {
  return wrap_(function () {
    authz_(token, ['roles.manage']);
    return TASKS.filter(function (t) {
      return !t.auto;
    }).map(function (t) {
      return {
        id: t.id,
        group: t.group,
        label: t.label,
        desc: t.desc,
        sensitive: !!t.sensitive,
        whole_estate: WHOLE_ESTATE_TASKS.indexOf(t.id) >= 0
      };
    });
  });
}

function api_listRoles(token) {
  return wrap_(function () {
    authz_(token, ['roles.manage', 'users.manage']);
    const users = dbAll_(SHEETS.USERS);
    return dbAll_(SHEETS.ROLES).map(function (raw) {
      const r = effectiveRole_(raw),
        def = raw.is_admin ? null : roleTypeDef_(r.role_type);
      return {
        role_id: r.role_id,
        role_name: r.role_name,
        description: r.description,
        is_admin: r.is_admin,
        active: r.active,
        role_type: raw.is_admin ? 'admin' : r.role_type,
        type_label: raw.is_admin ? 'Admin' : def ? def.label : 'Custom',
        sees: def ? def.sees : [],
        fields_needed: def ? def.fields : 'depends',
        field_scope: r.is_admin ? 'all' : r.field_scope || 'assigned',
        tasks: r.is_admin
          ? TASKS.map(function (t) {
              return t.id;
            })
          : expandTasks_(
              String(r.tasks || '')
                .split(',')
                .filter(Boolean)
            ).filter(function (t) {
              return (r.field_scope || 'assigned') !== 'assigned' || WHOLE_ESTATE_TASKS.indexOf(t) < 0;
            }),
        user_count: users.filter(function (u) {
          return u.role_id === r.role_id && u.active;
        }).length
      };
    });
  });
}

/** The role types with their tasks (named) and what each gives: the choices of the Job roles screen. */
function api_listRoleTypes(token) {
  return wrap_(function () {
    authz_(token, ['roles.manage', 'users.manage']);
    const label = {};
    TASKS.forEach(function (t) {
      label[t.id] = t.label;
    });
    return ROLE_TYPES.map(function (t) {
      return {
        id: t.id,
        label: t.label,
        summary: t.summary,
        scope: t.scope,
        fields: t.fields,
        sees: t.sees,
        tasks: (t.tasks || []).map(function (id) {
          return label[id] || id;
        })
      };
    });
  });
}

function api_saveRole(token, r) {
  return wrap_(function () {
    const c = authz_(token, ['roles.manage']);
    r = r || {};
    const name = cleanText_(r.role_name, 50, 'Role name', true);
    const desc = cleanText_(r.description, 200, 'Description', false);
    // the TYPE of the role: a typed role takes its tasks and field scope from the type; only 'custom' (also what an older app sends: no type) uses the ticked tasks
    const type = r.role_type === undefined || r.role_type === null || r.role_type === '' ? 'custom' : String(r.role_type);
    const typeDef = roleTypeDef_(type);
    if (!typeDef) fail_('Choose a role type.', 'VALIDATION');
    if (type !== 'custom') {
      r.tasks = typeDef.tasks.slice();
      r.field_scope = typeDef.scope;
    }
    const scope = String(r.field_scope || 'assigned');
    if (FIELD_SCOPES.indexOf(scope) < 0) fail_('Choose which fields this role can record on.', 'VALIDATION');
    const valid = {};
    TASKS.forEach(function (t) {
      valid[t.id] = t;
    });
    const tasks = expandTasks_(Array.isArray(r.tasks) ? r.tasks : []); // an old phone app may still send 'dashboard.view': it means both parts of Monitoring
    tasks.forEach(function (t) {
      if (!valid[t]) fail_('Unknown task: ' + String(t).slice(0, 40), 'VALIDATION');
      if (scope === 'assigned' && WHOLE_ESTATE_TASKS.indexOf(t) >= 0)
        fail_(
          valid[t].label +
            ' compares the whole estate, so it needs a job role that is not limited to its own fields. Choose "Every field" or "Drone fields" for this role or untick it.',
          'VALIDATION'
        );
      if (valid[t].sensitive && !c.isAdmin) fail_('Only an Admin can grant "' + valid[t].label + '".', 'FORBIDDEN');
    });
    return withLock_(function () {
      const roles = dbAll_(SHEETS.ROLES);
      if (
        roles.some(function (x) {
          return x.role_name.toLowerCase() === name.toLowerCase() && x.role_id !== r.role_id;
        })
      )
        fail_('A role with this name already exists.', 'VALIDATION');
      if (r.role_id) {
        const cur = roles.filter(function (x) {
          return x.role_id === r.role_id;
        })[0];
        if (!cur) fail_('Role not found.', 'VALIDATION');
        if (cur.is_admin) fail_('The Admin role cannot be changed.', 'FORBIDDEN');
        if (
          !c.isAdmin &&
          String(cur.tasks || '')
            .split(',')
            .some(function (t) {
              return valid[t] && valid[t].sensitive;
            })
        ) {
          fail_('Only an Admin can change a role that holds sensitive tasks.', 'FORBIDDEN');
        }
        const active = r.active !== false;
        if (
          !active &&
          dbAll_(SHEETS.USERS).some(function (u) {
            return u.role_id === cur.role_id && u.active;
          })
        )
          fail_('This role still has active users. Move or deactivate them first.', 'VALIDATION');
        dbUpdate_(SHEETS.ROLES, cur._row, {
          role_name: name,
          description: desc,
          tasks: tasks.join(','),
          field_scope: scope,
          role_type: type,
          active: active,
          updated_at: nowIso_()
        });
        audit_(c.user.username, 'ROLE_UPDATE', 'role', cur.role_id, { name: name, tasks: tasks, scope: scope, active: active });
        return cur.role_id;
      }
      const id = newId_('ROLE');
      dbAppend_(SHEETS.ROLES, [
        {
          role_id: id,
          role_name: name,
          description: desc,
          tasks: tasks.join(','),
          field_scope: scope,
          role_type: type,
          is_admin: false,
          active: true,
          created_at: nowIso_(),
          updated_at: nowIso_()
        }
      ]);
      audit_(c.user.username, 'ROLE_CREATE', 'role', id, { name: name, tasks: tasks, scope: scope });
      return id;
    });
  });
}

// ---------------------------------------------------------------- users
function api_listUsers(token) {
  return wrap_(function () {
    authz_(token, ['users.manage']);
    const roles = {};
    dbAll_(SHEETS.ROLES).forEach(function (r) {
      roles[r.role_id] = effectiveRole_(r);
    });
    const fields = dbAll_(SHEETS.FIELDS);
    const now = nowIso_();
    return dbAll_(SHEETS.USERS).map(function (u) {
      const r = roles[u.role_id] || {};
      const divs = userDivisions_(u),
        direct = fields.filter(function (f) {
          return f.afo_user_id === u.user_id && f.active;
        });
      const mine = fields.filter(function (f) {
        return f.active && (f.afo_user_id === u.user_id || divs.indexOf(f.division_id) >= 0);
      });
      return {
        user_id: u.user_id,
        username: u.username,
        display_name: u.display_name,
        role_id: u.role_id,
        role_name: r.role_name || '?',
        is_admin: !!r.is_admin,
        field_scope: r.is_admin ? 'all' : r.field_scope || 'assigned',
        active: u.active,
        must_change: u.must_change,
        default_username: userDefaultName_(u),
        renamed: userDefaultName_(u) !== u.username,
        locked: !!(u.locked_until && u.locked_until > now),
        last_login: u.last_login,
        field_count: mine.length,
        field_ha: round_(
          mine.reduce(function (s, f) {
            return s + (f.area_ha || 0);
          }, 0),
          1
        ),
        field_ids: direct.map(function (f) {
          return f.field_id;
        }),
        division_ids: divs
      };
    });
  });
}

/** The division ids of a list, checked (they must exist and be active), as the comma list that is stored. */
function cleanDivisionIds_(list) {
  const divs = {};
  dbAll_(SHEETS.DIVISIONS).forEach(function (d) {
    divs[d.division_id] = d;
  });
  const out = [];
  (Array.isArray(list) ? list : []).forEach(function (id) {
    if (!divs[id] || divs[id].active === false) fail_('A selected division was not found.', 'VALIDATION');
    if (out.indexOf(id) < 0) out.push(id);
  });
  return out.join(',');
}

/** Set exactly which fields belong to this user (used for roles with scope "assigned"). */
function assignFields_(userId, wanted) {
  const fields = dbAll_(SHEETS.FIELDS);
  const want = {};
  (wanted || []).forEach(function (id) {
    want[id] = true;
  });
  const known = {};
  fields.forEach(function (f) {
    known[f.field_id] = f;
  });
  Object.keys(want).forEach(function (id) {
    if (!known[id] || !known[id].active) fail_('A selected field was not found.', 'VALIDATION');
  });
  const moves = [],
    now = nowIso_();
  fields.forEach(function (f) {
    if (want[f.field_id] && f.afo_user_id !== userId) moves.push({ row: f._row, patch: { afo_user_id: userId, updated_at: now } });
    else if (!want[f.field_id] && f.afo_user_id === userId) moves.push({ row: f._row, patch: { afo_user_id: '', updated_at: now } });
  });
  dbUpdateMany_(SHEETS.FIELDS, moves);
  return moves.length;
}

function api_saveUser(token, u) {
  return wrap_(function () {
    const c = authz_(token, ['users.manage']);
    u = u || {};
    const display = cleanText_(u.display_name, 60, 'Name', true);
    return withLock_(function () {
      const users = dbAll_(SHEETS.USERS),
        roles = dbAll_(SHEETS.ROLES);
      const role = effectiveRole_(
        roles.filter(function (r) {
          return r.role_id === u.role_id;
        })[0]
      );
      if (!role || !role.active) fail_('Choose an active job role.', 'VALIDATION');
      if (role.is_admin && !c.isAdmin) fail_('Only an Admin can assign the Admin role.', 'FORBIDDEN');
      const assigned = !role.is_admin && (role.field_scope || 'assigned') === 'assigned';
      if (u.user_id) {
        const cur = users.filter(function (x) {
          return x.user_id === u.user_id;
        })[0];
        if (!cur) fail_('User not found.', 'VALIDATION');
        const curRole =
          roles.filter(function (r) {
            return r.role_id === cur.role_id;
          })[0] || {};
        if (curRole.is_admin && !c.isAdmin) fail_('Only an Admin can change an Admin user.', 'FORBIDDEN');
        const active = u.active !== false;
        if (cur.user_id === c.user.user_id && !active) fail_('You cannot deactivate your own account.', 'VALIDATION');
        if (curRole.is_admin && (!role.is_admin || !active) && activeAdminCount_(users, roles, cur.user_id) < 1)
          fail_('There must be at least one active Admin.', 'VALIDATION');
        const divIds = assigned ? cleanDivisionIds_(u.division_ids) : '';
        // the Admin may also change the username (the old one stays on the account, so earlier entries still belong to it)
        const newName = u.username === undefined ? cur.username : String(u.username).trim().toLowerCase();
        if (newName !== cur.username) {
          if (!USERNAME_RE.test(newName)) fail_('Username must be 3-30 characters: lowercase letters, digits, dot, dash, underscore.', 'VALIDATION');
          if (usernameTaken_(users, newName, cur.user_id)) fail_('That username is taken.', 'VALIDATION');
        }
        assignFields_(cur.user_id, assigned ? u.field_ids : []);
        if (newName !== cur.username) {
          renameUser_(cur, newName);
          audit_(c.user.username, 'USERNAME_CHANGE', 'user', cur.user_id, { from: cur.username, to: newName });
        }
        dbUpdate_(SHEETS.USERS, cur._row, {
          display_name: display,
          role_id: role.role_id,
          active: active,
          division_ids: divIds,
          updated_at: nowIso_()
        });
        if (!active) revokeDevices_(cur.user_id);
        audit_(c.user.username, 'USER_UPDATE', 'user', cur.user_id, {
          role: role.role_name,
          active: active,
          fields: assigned ? (u.field_ids || []).length : 0,
          divisions: divIds
        });
        return { user_id: cur.user_id };
      }
      const uname = String(u.username || '')
        .trim()
        .toLowerCase();
      if (!USERNAME_RE.test(uname)) fail_('Username must be 3-30 characters: lowercase letters, digits, dot, dash, underscore.', 'VALIDATION');
      if (usernameTaken_(users, uname, '')) fail_('That username is taken.', 'VALIDATION'); // also names an older account used to have
      const newDivs = assigned ? cleanDivisionIds_(u.division_ids) : ''; // check the divisions first: nothing is changed until everything is valid
      const temp = tempPassword_(role.is_admin);
      const id = newId_('USR');
      if (assigned && (u.field_ids || []).length) assignFields_(id, u.field_ids);
      dbAppend_(SHEETS.USERS, [
        {
          user_id: id,
          division_ids: newDivs,
          username: uname,
          display_name: display,
          role_id: role.role_id,
          pw_hash: makeHash_(temp),
          active: true,
          must_change: true,
          failed_count: 0,
          locked_until: '',
          last_login: '',
          created_at: nowIso_(),
          created_by: c.user.username,
          updated_at: nowIso_(),
          default_username: uname,
          prev_usernames: ''
        }
      ]);
      audit_(c.user.username, 'USER_CREATE', 'user', id, {
        username: uname,
        role: role.role_name,
        fields: assigned ? (u.field_ids || []).length : 0
      });
      return { user_id: id, username: uname, temp_password: temp };
    });
  });
}

/** Admin: delete an account for good. The entries it made keep the username they were made under. Not your own account, and never the last active Admin. Its fields become unassigned and its phones are signed out. */
function api_deleteUser(token, userId) {
  return wrap_(function () {
    const c = authz_(token, ['users.manage']);
    return withLock_(function () {
      const users = dbAll_(SHEETS.USERS),
        roles = dbAll_(SHEETS.ROLES),
        cur = users.filter(function (x) {
          return x.user_id === userId;
        })[0];
      if (!cur) fail_('User not found.', 'VALIDATION');
      if (cur.user_id === c.user.user_id) fail_('You cannot delete your own account.', 'VALIDATION');
      const role =
        roles.filter(function (r) {
          return r.role_id === cur.role_id;
        })[0] || {};
      if (role.is_admin && !c.isAdmin) fail_('Only an Admin can delete an Admin user.', 'FORBIDDEN');
      if (role.is_admin && activeAdminCount_(users, roles, cur.user_id) < 1) fail_('There must be at least one active Admin.', 'VALIDATION');
      assignFields_(cur.user_id, []);
      revokeDevices_(cur.user_id);
      dbDeleteRow_(SHEETS.USERS, cur._row);
      audit_(c.user.username, 'USER_DELETE', 'user', cur.user_id, { username: cur.username, role: role.role_name || '' });
      return { deleted: cur.username };
    });
  });
}

function api_resetPassword(token, userId) {
  return wrap_(function () {
    const c = authz_(token, ['users.manage']);
    return withLock_(function () {
      const cur = dbAll_(SHEETS.USERS).filter(function (x) {
        return x.user_id === userId;
      })[0];
      if (!cur) fail_('User not found.', 'VALIDATION');
      const role =
        dbAll_(SHEETS.ROLES).filter(function (r) {
          return r.role_id === cur.role_id;
        })[0] || {};
      if (role.is_admin && !c.isAdmin) fail_('Only an Admin can reset an Admin password.', 'FORBIDDEN');
      const temp = tempPassword_(!!role.is_admin);
      dbUpdate_(SHEETS.USERS, cur._row, { pw_hash: makeHash_(temp), must_change: true, failed_count: 0, locked_until: '', updated_at: nowIso_() });
      revokeDevices_(cur.user_id); // the phones of this account sign in again with the new password
      audit_(c.user.username, 'PASSWORD_RESET', 'user', cur.user_id, { username: cur.username });
      return { username: cur.username, temp_password: temp };
    });
  });
}

/** A person changes their own username (the current password confirms it). The old one stays on the account for the entries made under it. */
function api_changeUsername(token, newName, password) {
  return wrap_(function () {
    const c = authz_(token, null);
    const uname = String(newName || '')
      .trim()
      .toLowerCase();
    if (!USERNAME_RE.test(uname)) fail_('Username must be 3-30 characters: lowercase letters, digits, dot, dash, underscore.', 'VALIDATION');
    return withLock_(function () {
      const users = dbAll_(SHEETS.USERS),
        user = users.filter(function (u) {
          return u.user_id === c.user.user_id;
        })[0];
      if (!verifyHash_(String(password || ''), user.pw_hash)) {
        audit_(user.username, 'USERNAME_CHANGE_FAIL', 'user', user.user_id, 'wrong password');
        fail_('Your password is not correct.', 'VALIDATION');
      }
      if (uname === user.username) fail_('That is already your username.', 'VALIDATION');
      if (usernameTaken_(users, uname, user.user_id)) fail_('That username is taken.', 'VALIDATION');
      renameUser_(user, uname);
      audit_(uname, 'USERNAME_CHANGE', 'user', user.user_id, { from: user.username, to: uname });
      return meOf_(ctx_(token));
    });
  });
}

/** Admin: put an account's username back to the one it was created with (its password is reset separately). */
function api_resetUsername(token, userId) {
  return wrap_(function () {
    const c = authz_(token, ['users.manage']);
    return withLock_(function () {
      const users = dbAll_(SHEETS.USERS),
        cur = users.filter(function (x) {
          return x.user_id === userId;
        })[0];
      if (!cur) fail_('User not found.', 'VALIDATION');
      const role =
        dbAll_(SHEETS.ROLES).filter(function (r) {
          return r.role_id === cur.role_id;
        })[0] || {};
      if (role.is_admin && !c.isAdmin) fail_('Only an Admin can reset an Admin username.', 'FORBIDDEN');
      const def = userDefaultName_(cur);
      if (cur.username === def) fail_('This account still has its original username.', 'VALIDATION');
      if (usernameTaken_(users, def, cur.user_id)) fail_('The original username (' + def + ') is now used by another account.', 'VALIDATION');
      renameUser_(cur, def);
      audit_(c.user.username, 'USERNAME_RESET', 'user', cur.user_id, { from: cur.username, to: def });
      return { username: def, was: cur.username };
    });
  });
}

function api_unlockUser(token, userId) {
  return wrap_(function () {
    const c = authz_(token, ['users.manage']);
    return withLock_(function () {
      const cur = dbAll_(SHEETS.USERS).filter(function (x) {
        return x.user_id === userId;
      })[0];
      if (!cur) fail_('User not found.', 'VALIDATION');
      dbUpdate_(SHEETS.USERS, cur._row, { failed_count: 0, locked_until: '' });
      audit_(c.user.username, 'USER_UNLOCK', 'user', cur.user_id, '');
      return true;
    });
  });
}

// ---------------------------------------------------------------- audit & home checklist
function api_listAudit(token, limit) {
  return wrap_(function () {
    authz_(token, ['audit.view']);
    const n = Math.min(Math.max(parseInt(limit, 10) || 200, 1), 500);
    return dbAll_(SHEETS.AUDIT)
      .slice(-n)
      .reverse()
      .map(function (a) {
        return { ts: a.ts, user: a.user, action: a.action, entity: a.entity, entity_id: a.entity_id, details: a.details };
      });
  });
}

function api_setupStatus(token) {
  return wrap_(function () {
    const c = authz_(token, null);
    if (!c.isAdmin) return { admin: false, steps: [] };
    const estate = dbAll_(SHEETS.ESTATE)[0];
    const fields = fieldsAll_().filter(function (f) {
      return f.active;
    });
    const complete = fields.filter(fieldComplete_).length;
    const divTaken = {};
    dbAll_(SHEETS.USERS).forEach(function (u) {
      if (u.active)
        userDivisions_(u).forEach(function (d) {
          divTaken[d] = true;
        });
    });
    const unassigned = fields.filter(function (f) {
      return !f.afo_user_id && !divTaken[f.division_id];
    }).length;
    const pk = {};
    dbAll_(SHEETS.PARAMS).forEach(function (p) {
      pk[p.key] = true;
    });
    const ratesSet = ['cm_wage_day', 'cm_extra_block_pay', 'drone_rate_per_ha', 'price_zinc_per_kg'].filter(function (k) {
      return pk[k];
    }).length;
    const roleById = {};
    dbAll_(SHEETS.ROLES).forEach(function (r) {
      roleById[r.role_id] = effectiveRole_(r);
    });
    const staff = dbAll_(SHEETS.USERS).filter(function (u) {
      return u.active && roleById[u.role_id] && !roleById[u.role_id].is_admin;
    });
    const afos = staff.filter(function (u) {
      return (
        (roleById[u.role_id].field_scope || 'assigned') === 'assigned' &&
        fields.some(function (f) {
          return f.afo_user_id === u.user_id;
        })
      );
    }).length;
    const today = todayStr_();
    const drone = fields.filter(function (f) {
        return partHa_(f, 'Drone') > 0;
      }),
      manual = fields.filter(function (f) {
        return partHa_(f, 'Manual') > 0;
      });
    const haOf = function (l, m) {
      return round_(
        l.reduce(function (s, f) {
          return s + partHa_(f, m);
        }, 0),
        1
      );
    };
    const plToday = dbAll_(SHEETS.LEAF).filter(function (r) {
      return r.status === 'Active' && r.date === today;
    });
    const stats = {
      fields: fields.length,
      complete: complete,
      drone: drone.length,
      drone_ha: haOf(drone, 'Drone'),
      manual: manual.length,
      manual_ha: haOf(manual, 'Manual'),
      mixed: fields.filter(function (f) {
        return f.method === 'Mixed';
      }).length,
      ha: round_(
        fields.reduce(function (t, f) {
          return t + (f.area_ha || 0);
        }, 0),
        1
      ),
      users: staff.length,
      spray_today: dbAll_(SHEETS.SPRAY).filter(function (r) {
        return r.status === 'Active' && r.date === today;
      }).length,
      pluck_today: plToday.length,
      ha_today: round_(
        plToday.reduce(function (s, r) {
          return s + (Number(r.area_ha) || 0);
        }, 0),
        2
      )
    };
    return {
      admin: true,
      stats: stats,
      steps: [
        { label: 'Estate and divisions created', done: !!estate, detail: estate ? estate.name : '', task: 'estate.manage' },
        {
          label: 'Fields created and filled in (area, last prune date, VP/SD, drone area)',
          done: fields.length > 0 && complete === fields.length,
          detail: complete + ' of ' + fields.length + ' fields complete',
          task: 'estate.manage'
        },
        {
          label: 'Cost rates entered (daily wage, overtime pay, drone charge, Zinc price)',
          done: ratesSet >= 3,
          detail: ratesSet + ' of 4 key rates set',
          task: 'params.manage'
        },
        {
          label: 'Foliar plan entered (kg per ha of Zinc, Epsom salt, Wuxal and Urea or T65)',
          done: plansAll_().length > 0,
          detail: plansAll_().length + ' plans',
          task: 'foliar.plan'
        },
        { label: 'Staff accounts created (AFOs, pilots, viewers)', done: staff.length > 0, detail: staff.length + ' accounts', task: 'users.manage' },
        {
          label: 'Every field assigned to an AFO',
          done: fields.length > 0 && unassigned === 0,
          detail: unassigned + ' fields have no AFO; ' + afos + ' AFOs have fields',
          task: 'users.manage'
        }
      ]
    };
  });
}

// ---- Util.gs
/** Shared helpers: errors, dates, ids, validation, sheet access. */

function AppError(message, code) {
  this.name = 'AppError';
  this.message = message;
  this.code = code || 'ERROR';
}
AppError.prototype = Object.create(Error.prototype);

function fail_(message, code) {
  throw new AppError(message, code);
}

/** Wrap every client-callable function: never leak stack traces, always return {ok,...}. */
function wrap_(fn) {
  try {
    return { ok: true, data: withRequest_(fn) };
  } catch (e) {
    if (e instanceof AppError || (e && e.name === 'AppError')) return { ok: false, error: e.message, code: e.code };
    console.error('Unexpected: ' + (e && e.stack ? e.stack : e));
    return { ok: false, error: 'Unexpected error. Please try again or contact the Admin.', code: 'UNEXPECTED' };
  }
}
/** Run fn as one request: the sheets it reads are read once (see REQ_ below). */
function withRequest_(fn) {
  REQ_.depth++;
  try {
    return fn();
  } finally {
    if (REQ_.depth === 1) flushChanges_(); // what this call wrote reaches the change feed (see below)
    if (--REQ_.depth === 0) reqEnd_();
  }
}

// ---------- what one API call has already read
/** Inside one API call (wrap_) a sheet is read once: dbAll_ keeps what it read and hands out COPIES (callers sort and change what they get). A write to a sheet (dbAppend_, dbUpdate_,
 *  dbUpdateMany_, dbDeleteRow_) drops that sheet's copy, and taking the lock drops all of them (another request may have written while this one waited). Outside wrap_ (the owner's
 *  functions in the editor) nothing is kept. */
const REQ_ = { depth: 0, rows: {}, book: null, sheets: {} };
/** Forget what was read: of one sheet (name), or of all of them. */
function reqClear_(name) {
  if (name) delete REQ_.rows[name];
  else REQ_.rows = {};
}
/** The call is over: forget everything, also the open spreadsheet. */
function reqEnd_() {
  REQ_.rows = {};
  REQ_.book = null;
  REQ_.sheets = {};
}

// ---------- dates & ids ----------
function tz_() {
  return Session.getScriptTimeZone() || 'Asia/Colombo';
}
function nowIso_() {
  return Utilities.formatDate(new Date(), tz_(), "yyyy-MM-dd'T'HH:mm:ss");
}
function todayStr_() {
  return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
}

function isDate_(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
}
function addDays_(s, n) {
  const d = new Date(s + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
function daysBetween_(a, b) {
  return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 86400000);
}
function isTime_(s) {
  return typeof s === 'string' && /^([01]\d|2[0-3]):[0-5]\d$/.test(s);
}
function minutes_(s) {
  return parseInt(s.slice(0, 2), 10) * 60 + parseInt(s.slice(3, 5), 10);
}

function newId_(prefix) {
  return prefix + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
}

/** Cryptographically random string from an unambiguous alphabet (256 divisible by 32 = unbiased). */
function randomString_(n) {
  const alphabet = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789!';
  let out = '';
  while (out.length < n) {
    const hex = Utilities.getUuid().replace(/-/g, '');
    for (let i = 0; i + 1 < hex.length && out.length < n; i += 2) {
      out += alphabet[parseInt(hex.substr(i, 2), 16) % 32];
    }
  }
  return out;
}

// ---------- value cleaning ----------
function cleanText_(v, max, label, required) {
  let s = v === null || v === undefined ? '' : String(v);
  s = s
    .replace(/[\u0000-\u001F\u007F]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (required && !s) fail_((label || 'Value') + ' is required.', 'VALIDATION');
  if (s.length > (max || 200)) fail_((label || 'Value') + ' is too long (max ' + (max || 200) + ').', 'VALIDATION');
  return s;
}
/** Parse optional/required number; returns '' when blank and not required. */
function cleanNum_(v, label, opts) {
  opts = opts || {};
  if (v === null || v === undefined || String(v).trim() === '') {
    if (opts.required) fail_(label + ' is required.', 'VALIDATION');
    return '';
  }
  const n = Number(String(v).trim());
  if (!isFinite(n)) fail_(label + ' must be a number.', 'VALIDATION');
  if (opts.int && Math.floor(n) !== n) fail_(label + ' must be a whole number.', 'VALIDATION');
  if (opts.min !== undefined && n < opts.min) fail_(label + ' must be at least ' + opts.min + '.', 'VALIDATION');
  if (opts.gt !== undefined && n <= opts.gt) fail_(label + ' must be greater than ' + opts.gt + '.', 'VALIDATION');
  if (opts.max !== undefined && n > opts.max) fail_(label + ' must be at most ' + opts.max + '.', 'VALIDATION');
  return n;
}
function round_(n, d) {
  const f = Math.pow(10, d);
  return Math.round(n * f) / f;
}
function asBool_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

// ---------- sheet access ----------
function ssId_() {
  const id = PropertiesService.getScriptProperties().getProperty('SSID');
  if (!id) fail_('App is not set up. Run setupApp() once from the script editor.', 'NOT_SETUP');
  return id;
}
function sheet_(name) {
  if (REQ_.depth && REQ_.sheets[name]) return REQ_.sheets[name];
  const ss = REQ_.depth ? REQ_.book || (REQ_.book = SpreadsheetApp.openById(ssId_())) : SpreadsheetApp.openById(ssId_());
  let sh = ss.getSheetByName(name);
  if (!sh && LAZY_SHEETS.indexOf(name) >= 0) {
    // added after the first release: create it on first use, so nobody has to run setupApp() just for this
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    formatTextColumns_(sh, name);
  }
  if (!sh) fail_('Sheet "' + name + '" is missing. Run setupApp().', 'NOT_SETUP');
  if (REQ_.depth) REQ_.sheets[name] = sh;
  return sh;
}

/** Sheets that were added after the first release: made on first use, so nobody has to run setupApp() just for them. */
const LAZY_SHEETS = [SHEETS.PLANS, SHEETS.TEMPLATE, SHEETS.STAMPS, SHEETS.CHANGES, SHEETS.DEVICES, SHEETS.OPLOG, SHEETS.DRONE_DAYS, SHEETS.MANUAL_PLAN, SHEETS.PLUCK_PLAN, SHEETS.HAND_PLAN, SHEETS.FIELD_RELEASE, SHEETS.MIRROR_OUTBOX, SHEETS.ARCHIVE_INDEX];

/** Plain-text format for the text columns of a sheet: stops Sheets turning dates, months and ids into other types or evaluating '=...'. */
function formatTextColumns_(sh, name) {
  const maxRows = Math.max(sh.getMaxRows() - 1, 1);
  SCHEMA[name].forEach(function (c, i) {
    if (NUMERIC_COLS.indexOf(c) < 0 && BOOL_COLS.indexOf(c) < 0) sh.getRange(2, i + 1, maxRows, 1).setNumberFormat('@');
  });
}

function normCell_(col, v) {
  if (v instanceof Date) {
    if (col === 'month') return Utilities.formatDate(v, tz_(), 'yyyy-MM'); // "2026-11" typed into a sheet that is not text-formatted
    if (DATE_COLS.indexOf(col) >= 0) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
    if (TIME_COLS.indexOf(col) >= 0) return Utilities.formatDate(v, tz_(), 'HH:mm');
    return Utilities.formatDate(v, tz_(), "yyyy-MM-dd'T'HH:mm:ss");
  }
  if (BOOL_COLS.indexOf(col) >= 0) return asBool_(v);
  if (NUMERIC_COLS.indexOf(col) >= 0) return v === '' || v === null ? '' : Number(v);
  return v === null || v === undefined ? '' : typeof v === 'string' ? v : String(v);
}

/** Read all rows of a sheet as objects (with _row). Inside an API call a second read of the same sheet costs nothing (see REQ_); the rows are always copies. */
function dbAll_(name) {
  if (REQ_.depth && REQ_.rows[name]) return REQ_.rows[name].map(copyRow_);
  const sh = sheet_(name);
  const cols = SCHEMA[name];
  const n = sh.getLastRow();
  if (n < 2) {
    // an empty sheet is remembered too: a loop over the days of a year that reads an empty sheet each time (the Drone days sheet) was one spreadsheet call per day (24 s for the dashboard)
    if (REQ_.depth) REQ_.rows[name] = [];
    return [];
  }
  const vals = sh.getRange(2, 1, n - 1, cols.length).getValues();
  const rows = vals.map(function (r, i) {
    const o = { _row: i + 2 };
    for (let j = 0; j < cols.length; j++) o[cols[j]] = normCell_(cols[j], r[j]);
    return o;
  });
  if (REQ_.depth) {
    REQ_.rows[name] = rows;
    return rows.map(copyRow_);
  }
  return rows;
}
/** The rows of a sheet whose `date` column is one given day, as objects (with _row). Reads the date column (one narrow read), then only the rows from the first match to the last, instead of the
 *  whole sheet: for a screen about one day, on a sheet with thousands of rows. */
function dbWhereDate_(name, date) {
  if (REQ_.depth && REQ_.rows[name])
    return REQ_.rows[name]
      .filter(function (r) {
        return r.date === date;
      })
      .map(copyRow_);
  const sh = sheet_(name),
    cols = SCHEMA[name],
    ci = cols.indexOf('date'),
    n = sh.getLastRow();
  if (ci < 0 || n < 2) return [];
  const col = sh.getRange(2, ci + 1, n - 1, 1);
  let lo = -1,
    hi = -1;
  try {
    // the spreadsheet searches its own column (much faster than reading thousands of cells)
    col
      .createTextFinder(date)
      .matchEntireCell(true)
      .findAll()
      .forEach(function (c) {
        const i = c.getRow() - 2;
        if (lo < 0 || i < lo) lo = i;
        if (i > hi) hi = i;
      });
  } catch (e) {
    lo = hi = -1;
    col.getValues().forEach(function (r, i) {
      if (normCell_('date', r[0]) === date) {
        if (lo < 0) lo = i;
        hi = i;
      }
    });
  }
  if (lo < 0) return [];
  const out = [];
  sh.getRange(lo + 2, 1, hi - lo + 1, cols.length)
    .getValues()
    .forEach(function (r, k) {
      const o = { _row: lo + 2 + k };
      for (let j = 0; j < cols.length; j++) o[cols[j]] = normCell_(cols[j], r[j]);
      if (o.date === date) out.push(o);
    });
  return out;
}
function copyRow_(r) {
  return Object.assign({}, r);
}
function toRow_(name, obj) {
  return SCHEMA[name].map(function (c) {
    const v = obj[c];
    return v === undefined || v === null ? '' : v;
  });
}
/** Append many objects in one write. */
function dbAppend_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name);
  const rows = objs.map(function (o) {
    return toRow_(name, o);
  });
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, SCHEMA[name].length).setValues(rows);
  reqClear_(name);
  if (typeof mirrorNote_ === 'function') mirrorNote_('u', name, rows); // the backup (Mirror.gs; the phone engine has none). Before the feed: a write outside a lock flushes inside logChange_
  rows.forEach(function (r) {
    logChange_(name, r[0], 'u');
  });
}
/** Update many rows of one sheet with ONE read and ONE write: updates = [{row: sheet row (_row), patch: {column: value}}]. Call it inside the lock. (A loop of dbUpdate_ costs a read and a write per row.) */
function dbUpdateMany_(name, updates) {
  if (!updates.length) return;
  const sh = sheet_(name),
    cols = SCHEMA[name];
  const rows = updates.map(function (u) {
      return u.row;
    }),
    lo = Math.min.apply(null, rows),
    hi = Math.max.apply(null, rows);
  const range = sh.getRange(lo, 1, hi - lo + 1, cols.length),
    vals = range.getValues();
  updates.forEach(function (u) {
    const row = vals[u.row - lo];
    Object.keys(u.patch).forEach(function (k) {
      const j = cols.indexOf(k);
      if (j >= 0) row[j] = u.patch[k] === undefined || u.patch[k] === null ? '' : u.patch[k];
    });
  });
  range.setValues(vals);
  reqClear_(name);
  if (typeof mirrorNote_ === 'function')
    mirrorNote_(
      'u',
      name,
      updates.map(function (u) {
        return vals[u.row - lo];
      })
    );
  updates.forEach(function (u) {
    logChange_(name, vals[u.row - lo][0], 'u');
  });
}
/** Update one row (by _row) with a patch. */
function dbUpdate_(name, rowNumber, patch) {
  const sh = sheet_(name);
  const cols = SCHEMA[name];
  const cur = sh.getRange(rowNumber, 1, 1, cols.length).getValues()[0];
  const obj = {};
  for (let j = 0; j < cols.length; j++) obj[cols[j]] = cur[j];
  Object.keys(patch).forEach(function (k) {
    obj[k] = patch[k];
  });
  sh.getRange(rowNumber, 1, 1, cols.length).setValues([toRow_(name, obj)]);
  reqClear_(name);
  if (typeof mirrorNote_ === 'function') mirrorNote_('u', name, [toRow_(name, obj)]);
  logChange_(name, obj[cols[0]], 'u');
}
/** Delete one row (by _row). The rows below it move up: every _row read before is out of date. */
function dbDeleteRow_(name, rowNumber) {
  const note = typeof mirrorNote_ === 'function' && typeof mirrorOn_ === 'function' && mirrorOn_();
  const key = SYNC_TABLES.indexOf(name) >= 0 || note ? sheet_(name).getRange(rowNumber, 1, 1, 1).getValues()[0][0] : '';
  sheet_(name).deleteRow(rowNumber);
  reqClear_(name);
  if (note) mirrorNote_('d', name, [key]);
  logChange_(name, key, 'd');
}

// ---------- the change feed
/** Rows written in a synced table wait here until the call is over (or the lock is let go), then go to the Changes sheet in ONE write. A phone asks for what changed since it last asked (Sync.gs). */
let CHANGES_ = [];
function logChange_(name, key, op) {
  if (SYNC_TABLES.indexOf(name) < 0 || key === '' || key === undefined || key === null) return;
  CHANGES_.push([Date.now(), name, String(key), op]);
  if (!REQ_.depth && !LOCK_HELD_) flushChanges_(); // the owner's own functions (setup, imports) write outside a call
}
function flushChanges_() {
  if (typeof mirrorFlush_ === 'function') mirrorFlush_(); // the rows of this call for the backup (Mirror.gs)
  if (!CHANGES_.length) return;
  const rows = CHANGES_;
  CHANGES_ = [];
  try {
    const sh = sheet_(SHEETS.CHANGES);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    pruneChanges_(sh);
  } catch (e) {
    console.error('change feed failed: ' + e);
    bumpEpoch_(); // the phones cannot trust what they have: they take everything again
  }
}

/** Run fn while holding the script lock (serialises all writes). */
let LOCK_HELD_ = false;
function withLock_(fn) {
  if (LOCK_HELD_) return fn(); // already inside the lock (a nested call): the script lock is not re-entrant, so waiting for it would only time out
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (e) {
    fail_('The system is busy. Please try again in a moment.', 'BUSY');
  }
  reqClear_(); // another request may have written while this one waited: read again
  LOCK_HELD_ = true;
  try {
    return fn();
  } finally {
    LOCK_HELD_ = false;
    flushChanges_(); // inside the lock, so the order of the feed is the order of the writes
    lock.releaseLock();
  }
}

function audit_(user, action, entity, entityId, details) {
  try {
    dbAppend_(SHEETS.AUDIT, [
      {
        ts: nowIso_(),
        user: user || '',
        action: action,
        entity: entity || '',
        entity_id: entityId || '',
        details: typeof details === 'string' ? details.slice(0, 1000) : JSON.stringify(details || {}).slice(0, 1000)
      }
    ]);
  } catch (e) {
    console.error('audit failed: ' + e);
  }
}

// The local database engine of the phone. It is placed after the server code in one script (tools/build-engine.js), so it can use the server's own functions (api_*,
// dbAll_, ctxOfUser_ ...) and variables. It keeps a copy of the tables the account may see in the sheets of shims.js, takes in what the server sends (a snapshot, then
// the changes since), and runs the server's own api_* functions on that copy: the answer is the one the server would give, with no network.
//
// The engine itself does no networking: the page (or the service worker) asks the server and hands the answers in. The engine has
//   init(plan)                    open the stored copy (or start empty)       plan = { uid, tz, schema, fmt }
//   beginSnapshot / snapshotTable / finishSnapshot    take every table again (first copy, new epoch, new scope)
//   applyPull(res)                take in the changes of api_syncPull
//   run(fn, args, opId)           run an api_* function; a write (opId) is remembered until the server has done it
//   pendingKeys(opId) / ack(opId, server)    the server did (or refused) the operation: swap the phone's guess for the server's rows
//   status()                      { ready, since, epoch, scope, pending }
//   IO.store { load() -> {meta, tables}|null, saveTable(name, rows), saveMeta(meta), clear() }
var __ENG_FMT = 1;
var __ENG_READS = [
  'api_me',
  'api_listTasks',
  'api_getEstate',
  'api_listPlans',
  'api_foliarCalendar',
  'api_homeSummary',
  'api_listParams',
  'api_paramHistory',
  'api_entryFields',
  'api_dayRecords',
  'api_listRecords',
  'api_sprayDay',
  'api_todayPlan'
];
var __ENG_WRITES = ['api_saveSprayEvent', 'api_deleteSprayEvent', 'api_savePluck', 'api_voidRecord', 'api_editRecord', 'api_moveFoliarStamp'];
var __ENG = { uid: '', touched: null, adding: false };
// What the owner's tools and the plan file loader need but the phone does not carry (they stay on the server).
var FOLIAR_PLAN_FILE = null;
function requireOwner_() {
  throw new Error('Not available on the phone.');
}

// There are no sessions on the phone: the account is the one the copy was made for. The day and the time come from the phone's clock in the estate's time zone.
ctx_ = function (token) {
  var c = ctxOfUser_(__ENG.uid, token);
  if (!c) fail_('Account is not active.', 'SESSION_EXPIRED');
  return c;
};
// The phone keeps no change feed and no audit trail of its own (the server writes both when it does the operation); it only notes which rows an operation touched.
flushChanges_ = function () {};
audit_ = function () {};
logChange_ = function (name, key, op) {
  if (!__ENG.touched || SYNC_TABLES.indexOf(name) < 0 || key === '' || key === undefined || key === null) return;
  __ENG.touched.push({ t: name, k: String(key), kind: op === 'd' ? 'del' : __ENG.adding ? 'add' : 'upd' });
};
var __dbAppendReal = dbAppend_;
dbAppend_ = function (name, objs) {
  __ENG.adding = true;
  try {
    __dbAppendReal(name, objs);
  } finally {
    __ENG.adding = false;
  }
};

function __makeEngine(IO) {
  var E = { ready: false };
  var meta = null,
    dirty = {},
    saveTimer = null;
  var sheetOf = function (name) {
    return __SS.getSheetByName(name);
  };

  function initSheets() {
    __SS.sheets = [];
    Object.keys(SCHEMA).forEach(function (n) {
      __SS.insertSheet(n).setHeaders(SCHEMA[n]);
    });
  }
  function freshMeta(plan) {
    return { fmt: __ENG_FMT, schema: plan.schema, uid: plan.uid, epoch: '', scope: '', since: 0, loaded: {}, ready: false, pending: {} };
  }
  function markDirty(name) {
    dirty[name] = true;
    if (!saveTimer) saveTimer = setTimeout(saveNow, 300);
  }
  function touchMeta() {
    if (!saveTimer) saveTimer = setTimeout(saveNow, 300);
  }
  function saveNow() {
    saveTimer = null;
    if (!meta) return Promise.resolve();
    var names = Object.keys(dirty);
    dirty = {};
    var work = names.map(function (n) {
      return IO.store.saveTable(n, sheetOf(n).exportRows(SCHEMA[n].length));
    });
    work.push(IO.store.saveMeta(meta));
    return Promise.all(work).catch(function () {
      /* the storage refused (full): the copy still works from memory; the next start takes it again */
    });
  }
  function posMap(sh) {
    var pos = {},
      last = sh.getLastRow();
    for (var r = 2; r <= last; r++) {
      var row = sh.d[r - 1];
      if (row && row[0] !== '' && row[0] !== undefined) pos[String(row[0])] = r;
    }
    return pos;
  }
  function pad(row, n) {
    var o = new Array(n);
    for (var i = 0; i < n; i++) o[i] = row[i] === undefined || row[i] === null ? '' : row[i];
    return o;
  }
  /** Put rows in by key and take keys out. skip = { 'Table|key': true }: keys an operation of the phone is still changing (the server does not know that yet). */
  function applyRows(name, rows, deleted, skip) {
    var sh = sheetOf(name);
    if (!sh) return;
    var n = SCHEMA[name].length,
      pos = posMap(sh),
      changed = false;
    (rows || []).forEach(function (x) {
      var key = String(x[0]);
      if (skip && skip[name + '|' + key]) return;
      var at = pos[key],
        o = pad(x, n);
      if (at) sh.d[at - 1] = o;
      else {
        var r2 = sh.getLastRow() + 1;
        sh.d[r2 - 1] = o;
        sh.lastRow = r2;
        pos[key] = r2;
      }
      changed = true;
    });
    var gone = false;
    (deleted || []).forEach(function (key) {
      key = String(key);
      if (skip && skip[name + '|' + key]) return;
      var at = pos[key];
      if (at) {
        sh.d[at - 1] = null;
        delete pos[key];
        gone = true;
      }
    });
    if (gone) {
      sh.d = sh.d.filter(function (row, i) {
        return i === 0 || row;
      });
      sh.lastRow = sh.d.length;
      sh.stale = true;
      changed = true;
    }
    if (changed) {
      sh.maxRows = Math.max(sh.maxRows, sh.getLastRow() + 500);
      sh.version++;
      markDirty(name);
    }
  }
  function pendingSkip(exceptOp) {
    var skip = {};
    Object.keys(meta.pending).forEach(function (id) {
      if (id === exceptOp) return;
      meta.pending[id].touched.forEach(function (x) {
        skip[x.t + '|' + x.k] = true;
      });
    });
    return skip;
  }
  function applyServer(rows, deleted, skip) {
    Object.keys(rows || {}).forEach(function (t) {
      applyRows(t, rows[t], null, skip);
    });
    Object.keys(deleted || {}).forEach(function (t) {
      applyRows(t, null, deleted[t], skip);
    });
  }

  E.init = function (plan) {
    initSheets();
    // The server's tables have another layout than the code on this phone knows (the server was updated first): do nothing with the stored copy; the app updates itself
    // the next time it is opened with signal, and until then the screens ask the server.
    if (plan.schema !== syncSchemaSig_()) {
      E.outdated = true;
      E.ready = false;
      meta = freshMeta(plan);
      return Promise.resolve(E.status());
    }
    E.outdated = false;
    return IO.store.load().then(function (data) {
      meta = freshMeta(plan);
      if (data && data.meta && data.meta.fmt === __ENG_FMT && data.meta.schema === plan.schema && data.meta.uid === plan.uid) {
        meta = data.meta;
        Object.keys(data.tables || {}).forEach(function (n) {
          if (sheetOf(n) && SCHEMA[n]) sheetOf(n).importRows(SCHEMA[n], data.tables[n]);
        });
      } else if (data) return IO.store.clear();
    }).then(function () {
      __tz = plan.tz || 'Asia/Colombo';
      __ENG.uid = meta.uid;
      E.ready = !!meta.ready;
      return E.status();
    });
  };
  E.reset = function () {
    clearTimeout(saveTimer);
    saveTimer = null;
    dirty = {};
    meta = null;
    E.ready = false;
    __ENG.uid = '';
    initSheets();
    return IO.store.clear();
  };
  E.flush = function () {
    clearTimeout(saveTimer);
    return meta ? saveNow() : Promise.resolve();
  };

  // ---------- taking the server's rows in
  E.beginSnapshot = function () {
    meta.ready = false;
    meta.loaded = {};
    E.ready = false;
    SYNC_TABLES.forEach(function (n) {
      sheetOf(n).setHeaders(SCHEMA[n]);
      markDirty(n);
    });
  };
  E.snapshotTable = function (name, rows, done) {
    applyRows(name, rows, null, null);
    if (done) meta.loaded[name] = true;
  };
  E.finishSnapshot = function (info) {
    meta.since = info.since;
    meta.epoch = info.epoch;
    meta.scope = info.scope;
    meta.ready = SYNC_TABLES.every(function (n) {
      return meta.loaded[n];
    });
    E.ready = meta.ready;
    touchMeta();
    return saveNow().then(E.status);
  };
  E.applyPull = function (res) {
    applyServer(res.rows, res.deleted, pendingSkip(''));
    meta.since = res.now;
    meta.epoch = res.epoch;
    meta.scope = res.scope;
    touchMeta();
    return E.status();
  };

  // ---------- running the server's functions on the copy
  E.allowed = function (fn) {
    return E.ready && (__ENG_READS.indexOf(fn) >= 0 || __ENG_WRITES.indexOf(fn) >= 0);
  };
  E.run = function (fn, args, opId) {
    if (!E.ready) throw new Error('LOCAL_NOT_READY');
    if (!E.allowed(fn)) throw new Error('LOCAL_UNSUPPORTED: ' + fn);
    var isWrite = __ENG_WRITES.indexOf(fn) >= 0;
    if (isWrite && !opId) throw new Error('LOCAL_NEEDS_OPERATION_ID');
    var versions = {};
    SYNC_TABLES.forEach(function (n) {
      versions[n] = sheetOf(n).version;
    });
    __ENG.touched = [];
    var touched, out;
    try {
      out = globalThis[fn].apply(null, Array.isArray(args) ? args : []);
    } finally {
      touched = __ENG.touched;
      __ENG.touched = null;
      SYNC_TABLES.forEach(function (n) {
        if (sheetOf(n).version !== versions[n]) markDirty(n);
      });
    }
    out = JSON.parse(JSON.stringify(out === undefined ? null : out));
    if (!isWrite) {
      // a screen that only reads but had to make rows (a month's stamps are made the first time the month is opened, once, on the server): nothing of it stays on the phone
      if (touched.length) {
        removeAdds(touched);
        throw new Error('LOCAL_NEEDS_SERVER: ' + fn);
      }
      return { result: out };
    }
    if (out && out.ok) meta.pending[opId] = { fn: fn, touched: touched };
    else if (touched.length) removeAdds(touched); // the function refused the operation after changing something: nothing of it stays
    touchMeta();
    return { result: out, touched: touched.length };
  };
  function removeAdds(touched) {
    var by = {};
    touched.forEach(function (x) {
      if (x.kind === 'add') (by[x.t] = by[x.t] || []).push(x.k);
    });
    Object.keys(by).forEach(function (t) {
      applyRows(t, null, by[t], null);
    });
  }
  /** The rows an operation of the phone changed or deleted (not the ones it added): the server's version of them is asked for when the operation is answered. */
  E.pendingKeys = function (opId) {
    var out = {};
    ((meta.pending[opId] || { touched: [] }).touched || []).forEach(function (x) {
      if (x.kind === 'add') return;
      var list = out[x.t] || (out[x.t] = []);
      if (list.indexOf(x.k) < 0) list.push(x.k);
    });
    return out;
  };
  /** The server has done the operation (or refused it): the rows the phone added for it go, the server's own rows (the changes since the last pull, and the version of every row the
   *  operation touched) come in, in ONE step, so nothing flickers. server = { pull: api_syncPull answer | null, rows: {table: [rows]}, missing: {table: [keys]} } */
  E.ack = function (opId, server) {
    var op = meta.pending[opId];
    delete meta.pending[opId];
    if (op) removeAdds(op.touched);
    var skip = pendingSkip('');
    server = server || {};
    if (server.pull && !server.pull.snapshot) applyServer(server.pull.rows, server.pull.deleted, skip);
    applyServer(server.rows, server.missing, skip);
    if (server.pull && !server.pull.snapshot) {
      meta.since = server.pull.now;
      meta.epoch = server.pull.epoch;
      meta.scope = server.pull.scope;
    }
    touchMeta();
    return E.status();
  };
  E.status = function () {
    return { ready: E.ready, outdated: !!E.outdated, since: meta ? meta.since : 0, epoch: meta ? meta.epoch : '', scope: meta ? meta.scope : '', pending: meta ? Object.keys(meta.pending).length : 0 };
  };
  return E;
}

// The messages the page sends to the engine (the worker glue uses this inside the worker; the tests use it too).
//   state: { engine }   makeIO() builds the engine's IO when it starts   post(reply) sends an answer back
function __engineMessage(state, d, makeIO, post) {
  var id = d.id;
  function ok(v) {
    post({ id: id, ok: v === undefined ? null : v });
  }
  function err(e) {
    post({ id: id, err: String((e && e.message) || e) });
  }
  try {
    if (d.type === 'init') {
      state.engine = __makeEngine(makeIO());
      state.engine.init(d.plan).then(ok, err);
    } else if (!state.engine) err('LOCAL_NOT_READY');
    else if (d.type === 'beginSnapshot') {
      state.engine.beginSnapshot();
      ok(true);
    } else if (d.type === 'snapshotTable') {
      state.engine.snapshotTable(d.name, d.rows, d.done);
      ok(true);
    } else if (d.type === 'finishSnapshot') state.engine.finishSnapshot(d.info).then(ok, err);
    else if (d.type === 'applyPull') ok(state.engine.applyPull(d.res));
    else if (d.type === 'run') ok(state.engine.run(d.fn, d.args, d.opId));
    else if (d.type === 'pendingKeys') ok(state.engine.pendingKeys(d.opId));
    else if (d.type === 'ack') ok(state.engine.ack(d.opId, d.server));
    else if (d.type === 'flush') state.engine.flush().then(ok, err);
    else if (d.type === 'status') ok(state.engine.status());
    else if (d.type === 'reset')
      state.engine.reset().then(function () {
        state.engine = null;
        ok(true);
      }, err);
    else err('unknown message');
  } catch (e) {
    err(e);
  }
}

// Worker glue: runs the engine inside a Web Worker. The page talks to it with messages (handled by __engineMessage in core.js). The worker keeps the copy of the tables in
// IndexedDB; it does no networking (the page asks the server and hands the answers in).
if (typeof importScripts === 'function' && typeof self !== 'undefined' && typeof postMessage === 'function') {
  (function () {
    var state = { engine: null };
    var store = (function () {
      var dbp = null;
      function db() {
        if (!dbp)
          dbp = new Promise(function (res, rej) {
            var q = indexedDB.open('fsx-engine', 1);
            q.onupgradeneeded = function () {
              q.result.createObjectStore('kv');
            };
            q.onsuccess = function () {
              res(q.result);
            };
            q.onerror = function () {
              rej(q.error);
            };
          });
        return dbp;
      }
      function tx(mode, fn) {
        return db().then(function (d) {
          return new Promise(function (res, rej) {
            var t = d.transaction('kv', mode),
              out = fn(t.objectStore('kv'));
            t.oncomplete = function () {
              res(out);
            };
            t.onerror = t.onabort = function () {
              rej(t.error);
            };
          });
        });
      }
      return {
        load: function () {
          return tx('readonly', function (os) {
            var o = { tables: {}, meta: null, got: false },
              r = os.openCursor();
            r.onsuccess = function () {
              var c = r.result;
              if (!c) return;
              o.got = true;
              if (c.key === 'meta') o.meta = c.value;
              else if (String(c.key).indexOf('T:') === 0) o.tables[String(c.key).slice(2)] = c.value;
              c.continue();
            };
            return o;
          })
            .then(function (o) {
              return o.got ? o : null;
            })
            .catch(function () {
              return null;
            });
        },
        saveTable: function (n, rows) {
          return tx('readwrite', function (os) {
            os.put(rows, 'T:' + n);
          });
        },
        saveMeta: function (m) {
          return tx('readwrite', function (os) {
            os.put(m, 'meta');
          });
        },
        clear: function () {
          return tx('readwrite', function (os) {
            os.clear();
          }).catch(function () {});
        }
      };
    })();
    self.onmessage = function (ev) {
      __engineMessage(
        state,
        ev.data,
        function () {
          return { store: store };
        },
        function (m) {
          postMessage(m);
        }
      );
    };
  })();
}
