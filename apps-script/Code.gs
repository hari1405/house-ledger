/**
 * House Ledger — backend for the PWA (v2: family roles).
 *
 * Tabs:
 *   Transactions  one row per entry (never hard-deleted; soft-delete flag)
 *   Users         one row per person: role, hashed device key, invite state
 *   Categories    tiles per account (mom / us) and type (out / in), with optional subcategories
 *   Fixed         monthly fixed payments shown on the "Fixed" screen (team only)
 *   Archive       rows moved out by "Start fresh"
 *
 * Roles:
 *   admin  Hari: everything, plus family management
 *   team   Harini: everything except family management
 *   mom    Mom's money only (including private entries); no "Us"
 *   dad    only entries between Dad and Mom (his kanaku, Mom's own non-private ones)
 *
 * Each entry in Mom's account belongs to a "pot" (whose kanaku it is), set from the
 * logger's role: team (Hari and Harini), dad, or mom (her own spending, no balance).
 *
 * Every request is a POST with a text/plain JSON body: { key, action, ... }
 * Actions: join (no key), config, list, save, members, invite, remove, archive_all
 */

const SCHEMA = '9';
const TAB = { tx: 'Transactions', users: 'Users', cats: 'Categories', fixed: 'Fixed', archive: 'Archive', summaries: 'Summaries', review: 'ReviewQueue', rules: 'Rules' };
const SUMMARY_COLS = ['month', 'for_month', 'data', 'published_at', 'published_by'];
const REVIEW_COLS = ['id', 'email_id', 'date', 'time', 'bank', 'acct', 'channel', 'type', 'amount', 'payee', 'rrn', 'guess_account', 'guess_category', 'guess_sub', 'reason', 'status', 'resolved_note', 'raw_snippet'];
const RULES_COLS = ['pattern', 'mode', 'account', 'type', 'category', 'sub', 'note_template', 'min_amt', 'max_amt', 'hits', 'source', 'last_seen'];
const UPI_LABEL = 'UPI Transaction Alerts';
const TX_COLS = ['id', 'date', 'account', 'type', 'amount', 'category', 'note', 'mode',
                 'paid_by_me', 'logged_by', 'created_at', 'updated_at', 'deleted', 'private', 'pot', 'sub'];
const USER_COLS = ['name', 'role', 'key_hash', 'status', 'invite_hash', 'invite_expires', 'invite_attempts', 'joined_at'];
const CAT_COLS = ['account', 'type', 'name', 'top', 'subs', 'sub_required', 'hint'];
const FIXED_COLS = ['account', 'name', 'category', 'sub', 'amount', 'per_unit', 'unit', 'months', 'paid_by_me', 'typical'];
// typical: expected monthly amount for items without a fixed amount, used for estimates until there's history
const TEAM = ['admin', 'team'];
const INVITE_HOURS = 24;
const MAX_CODE_TRIES = 5;

// ---------- setup / migration ----------

/** Safe to run any time from the editor; requests also run it once per schema version. */
function setup() {
  ensureSchema_(true);
}

function ensureSchema_(force) {
  const props = PropertiesService.getScriptProperties();
  if (!force && props.getProperty('schema') === SCHEMA) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!force && props.getProperty('schema') === SCHEMA) return;
    const ss = SpreadsheetApp.getActive();

    const tx = sheet_(ss, TAB.tx, TX_COLS);
    setHeader_(tx, TX_COLS);
    tx.getRange('A:B').setNumberFormat('@');
    tx.getRange('K:L').setNumberFormat('@');

    // Users: v1 had [name, key] in plain text. Hash the keys and add roles.
    const users = sheet_(ss, TAB.users, USER_COLS);
    const uHead = users.getRange(1, 1, 1, users.getLastColumn()).getValues()[0];
    if (uHead[1] === 'key') {
      const old = users.getLastRow() > 1 ? users.getRange(2, 1, users.getLastRow() - 1, 2).getValues() : [];
      users.clearContents();
      setHeader_(users, USER_COLS);
      const rows = old.filter(r => r[0]).map((r, i) => [
        r[0], i === 0 ? 'admin' : 'team', r[1] ? hash_(String(r[1])) : '', r[1] ? 'active' : 'removed', '', '', 0, '']);
      if (rows.length) users.getRange(2, 1, rows.length, USER_COLS.length).setValues(rows);
    } else {
      setHeader_(users, USER_COLS);
    }

    const cats = sheet_(ss, TAB.cats, CAT_COLS);
    if (cats.getRange(1, 5).getValues()[0][0] !== 'subs' || cats.getLastRow() < 2) {
      cats.clearContents();
      setHeader_(cats, CAT_COLS);
      const rows = seedCategories_();
      cats.getRange(2, 1, rows.length, CAT_COLS.length).setValues(rows);
    }

    const fixed = sheet_(ss, TAB.fixed, FIXED_COLS);
    if (fixed.getRange(1, 1).getValues()[0][0] !== 'account' || fixed.getLastRow() < 2) {
      fixed.clearContents();
      setHeader_(fixed, FIXED_COLS);
      const rows = seedFixed_();
      fixed.getRange(2, 1, rows.length, FIXED_COLS.length).setValues(rows);
    }

    sheet_(ss, TAB.archive, TX_COLS);
    sheet_(ss, TAB.summaries, SUMMARY_COLS);

    // v9: dedicated "One-off" category for Us so big planned/unplanned spends stay separate from normal living
    if (!rows_(cats).some(r => r.account === 'us' && r.type === 'out' && r.name === 'One-off')) {
      cats.getRange(cats.getLastRow() + 1, 1, 1, CAT_COLS.length)
        .setValues([['us', 'out', 'One-off', '', 'Ceremony, Repair, Family education, Travel, Other', '', 'Big planned or unexpected one-offs']]);
    }

    // v8: automated UPI alert reconciliation queue + learned merchant rules
    const review = sheet_(ss, TAB.review, REVIEW_COLS);
    setHeader_(review, REVIEW_COLS);
    review.getRange('A:D').setNumberFormat('@');
    review.getRange('F:F').setNumberFormat('@');
    review.getRange('K:K').setNumberFormat('@');

    const rules = sheet_(ss, TAB.rules, RULES_COLS);
    if (rules.getLastRow() < 2) {
      setHeader_(rules, RULES_COLS);
      const rRows = seedRules_();
      rules.getRange(2, 1, rRows.length, RULES_COLS.length).setValues(rRows);
    }

    // v7: Harini is a homemaker, so Us income has no "Salary Harini" tile
    const catVals = cats.getDataRange().getValues();
    for (let i = catVals.length - 1; i > 0; i--) {
      if (catVals[i][0] === 'us' && catVals[i][1] === 'in' && catVals[i][2] === 'Salary Harini') cats.deleteRows(i + 1, 1);
    }

    // v6: Orphanage isn't a monthly payment, so drop it from Us fixed payments (Hari, Nov 2026)
    const fixedVals = fixed.getDataRange().getValues();
    for (let i = fixedVals.length - 1; i > 0; i--) {
      if (fixedVals[i][0] === 'us' && fixedVals[i][1] === 'Orphanage') fixed.deleteRows(i + 1, 1);
    }

    // v5: gifts and functions for Us (weddings, festivals), usually one-offs
    if (!rows_(cats).some(r => r.account === 'us' && r.type === 'out' && r.name === 'Gifts and functions')) {
      cats.getRange(cats.getLastRow() + 1, 1, 1, CAT_COLS.length)
        .setValues([['us', 'out', 'Gifts and functions', '', 'Wedding, Festival, Birthday, Other', '', 'Weddings, festivals, birthdays']]);
    }

    // v4: "typical" column on Fixed, so the monthly estimate has sensible numbers before any history exists
    if (fixed.getRange(1, 10).getValues()[0][0] !== 'typical') {
      fixed.getRange(1, 10).setValues([['typical']]).setFontWeight('bold');
      const typical = { 'mom|Nursing': 54000, 'mom|Electricity': 10000, 'us|Electricity': 1000, 'us|Gas': 450 };
      const fr = fixed.getLastRow() > 1 ? fixed.getRange(2, 1, fixed.getLastRow() - 1, 2).getValues() : [];
      fr.forEach((r, i) => {
        const t = typical[`${r[0]}|${r[1]}`];
        if (t) fixed.getRange(i + 2, 10).setValues([[t]]);
      });
    }

    // v3: Mama's monthly contribution gets its own "money received" category
    const catRows = rows_(cats);
    if (!catRows.some(r => r.account === 'mom' && r.type === 'in' && r.name === 'From Mama')) {
      cats.getRange(cats.getLastRow() + 1, 1, 1, CAT_COLS.length).setValues([['mom', 'in', 'From Mama', 'yes', '', '', 'Seshadri Mama']]);
    }

    const blank = ss.getSheetByName('Sheet1');
    if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
    props.setProperty('schema', SCHEMA);
  } finally {
    lock.releaseLock();
  }
}

function seedCategories_() {
  const rows = [];
  // [name, top, subs, sub_required, hint]
  const add = (account, type, list) => list.forEach(c =>
    rows.push([account, type, c[0], c[1] ? 'yes' : '', (c[2] || []).join(', '), c[3] ? 'yes' : '', c[4] || '']));

  add('mom', 'out', [
    ['Medicines', 1, [], 0, 'Pharmacy bills'],
    ['Groceries and milk', 1, ['Groceries', 'Vegetables and fruit', 'Milk'], 0, 'Provisions, vegetables, fruit, milk'],
    ['Care supplies', 1, ['Diapers', 'Underpads', 'Gloves', 'Other'], 0, 'Diapers, underpads, gloves'],
    ['Doctor and tests', 1, ['Doctor', 'Physio', 'Tests', 'Oxygen'], 0, 'Consultations, physio, labs, oxygen'],
    ['Patti Thatha needs', 1, [], 0, 'Their personal items'],
    ['Transport', 1, [], 0, 'Autos, cabs, trains'],
    ['Nursing and care staff', 0, [], 0, 'Nurse salary'],
    ['Household help', 0, ['Rajam', 'Sathya', 'Other'], 0, 'Rajam, Sathya'],
    ['Bills', 0, ['Electricity', 'Internet', 'Gas', 'TV', 'Newspaper'], 0, 'Electricity, internet, gas, TV, newspaper'],
    ['Rent', 0, [], 0, 'House rent'],
    ['Home and repairs', 0, [], 0, 'Fixes, appliances, furniture'],
    ['Family and giving', 0, ['Mission', 'Meera Patti', 'Donation', 'Gifts', 'Functions'], 0, 'Mission, Meera Patti, donations, gifts, functions'],
    ['Other', 0, [], 0, 'Anything else'],
  ]);
  add('mom', 'in', [['From Mom', 1], ['From Dad', 1], ['Other', 1]]);
  add('us', 'out', [
    ['Baby', 1, ['Diapers and wipes', 'Feeding', 'Clothes', 'Health and vaccines', 'Bath and skin care', 'Toys and gear', 'Other'], 1, ''],
    ['Groceries and milk', 1, ['Groceries', 'Vegetables and fruit', 'Milk'], 0, ''],
    ['Food outside', 1, ['Delivery', 'Eating out', 'Snacks'], 0, ''],
    ['Transport', 1, ['Petrol', 'Cab and auto', 'Vehicle service', 'Train and bus'], 0, ''],
    ['Shopping', 1, ['Clothes', 'Home items', 'Electronics', 'Personal care'], 0, ''],
    ['Health', 1, ['Doctor', 'Medicines', 'Tests'], 0, ''],
    ['Bills', 0, ['Electricity', 'Gas', 'Wi-Fi', 'Mobile'], 0, ''],
    ['Subscriptions', 0, ['Google', 'Claude', 'YouTube', 'Netflix', 'Hotstar', 'Spotify', 'Other'], 0, ''],
    ['Household help', 0, ['Rekha Aunty', 'Other'], 0, ''],
    ['Fun and travel', 0, ['Entertainment', 'Trips'], 0, ''],
    ['Family support', 0, ['Harini', 'Gobi', 'Dad', 'Patti Thatha Athai', 'Meera Patti', 'Other'], 0, ''],
    ['Giving', 0, ['Mission', 'Orphanage', 'Other'], 0, ''],
    ['Rent', 0, [], 0, ''],
    ['Savings and insurance', 0, ['RD Harini', 'RD Hari', 'LIC Hari', 'LIC Harini', 'Investment'], 0, 'Counted as saved, not spent'],
    ['Other', 0, [], 0, ''],
  ]);
  add('us', 'in', [['Salary Hari', 1], ['Other', 1]]);
  return rows;
}

function seedFixed_() {
  // [account, name, category, sub, amount, per_unit, unit, months, paid_by_me]
  return [
    ['mom', 'Nursing', 'Nursing and care staff', '', '', 900, 'days', 'all', '', 54000],
    ['mom', 'Mission', 'Family and giving', 'Mission', 9000, '', '', 'all', '', ''],
    ['mom', 'Meera Patti', 'Family and giving', 'Meera Patti', 1000, '', '', 'all', '', ''],
    ['mom', 'Internet', 'Bills', 'Internet', 1200, '', '', 'all', '', ''],
    ['mom', 'Electricity', 'Bills', 'Electricity', '', '', '', 'odd', '', 10000],
    ['mom', 'House rent (paid by us)', 'Rent', '', 30000, '', '', 'all', 'yes', ''],
    ['us', 'Rent', 'Rent', '', 25000, '', '', 'all', '', ''],
    ['us', 'Rekha Aunty', 'Household help', 'Rekha Aunty', 2500, '', '', 'all', '', ''],
    ['us', 'RD Harini', 'Savings and insurance', 'RD Harini', 20000, '', '', 'all', '', ''],
    ['us', 'RD Hari', 'Savings and insurance', 'RD Hari', 10000, '', '', 'all', '', ''],
    ['us', 'LIC Hari', 'Savings and insurance', 'LIC Hari', 10000, '', '', 'all', '', ''],
    ['us', 'LIC Harini', 'Savings and insurance', 'LIC Harini', 5000, '', '', 'all', '', ''],
    ['us', 'Investment', 'Savings and insurance', 'Investment', 23000, '', '', 'all', '', ''],
    ['us', 'Harini', 'Family support', 'Harini', 10000, '', '', 'all', '', ''],
    ['us', 'Gobi', 'Family support', 'Gobi', 10000, '', '', 'all', '', ''],
    ['us', 'Dad', 'Family support', 'Dad', 5000, '', '', 'all', '', ''],
    ['us', 'Patti Thatha Athai', 'Family support', 'Patti Thatha Athai', 4000, '', '', 'all', '', ''],
    ['us', 'Meera Patti', 'Family support', 'Meera Patti', 1000, '', '', 'all', '', ''],
    ['us', 'Mission', 'Giving', 'Mission', 1000, '', '', 'all', '', ''],
    ['us', 'Wi-Fi', 'Bills', 'Wi-Fi', 1200, '', '', 'all', '', ''],
    ['us', 'Mobile recharge', 'Bills', 'Mobile', 2500, '', '', 'all', '', ''],
    ['us', 'Subscriptions', 'Subscriptions', '', 5230, '', '', 'all', '', ''],
    ['us', 'Electricity', 'Bills', 'Electricity', '', '', '', 'all', '', 1000],
    ['us', 'Gas', 'Bills', 'Gas', '', '', '', 'all', '', 450],
  ];
}

// ---------- web app ----------

function doGet() {
  return json_({ ok: true, service: 'house-ledger' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'Bad request' });
  }
  try {
    ensureSchema_(false);
    if (req.action === 'join') return json_(join_(req));

    const user = auth_(req.key);
    if (!user) return json_({ ok: false, error: 'Invalid key' });
    const admin = user.role === 'admin';

    switch (req.action) {
      case 'config':  return json_({ ok: true, user: user.name, role: user.role, config: config_(user) });
      case 'list':    return json_({ ok: true, ...list_(req.month, user) });
      case 'save':    return json_({ ok: true, saved: save_(req.entries || [], user) });
      case 'members': return json_(admin ? { ok: true, members: members_() } : denied_());
      case 'invite':  return json_(admin ? { ok: true, ...invite_(req.name, req.role) } : denied_());
      case 'remove':  return json_(admin ? { ok: true, ...remove_(req.name, user) } : denied_());
      case 'archive_all': return json_(admin ? { ok: true, archived: archiveAll_() } : denied_());
      case 'export':  return json_(TEAM.includes(user.role) ? { ok: true, ...export_(req.from, req.to, user) } : denied_());
      case 'publish_summary': return json_(TEAM.includes(user.role) ? { ok: true, ...publishSummary_(req.summary, user) } : denied_());
      case 'summary': return json_({ ok: true, summary: summary_(req.month, user) });
      case 'review_list': return json_(TEAM.includes(user.role) ? { ok: true, pending: reviewList_() } : denied_());
      case 'rules_list':  return json_(TEAM.includes(user.role) ? { ok: true, rules: rulesList_() } : denied_());
      case 'review_resolve': return json_(TEAM.includes(user.role) ? { ok: true, ...reviewResolve_(req.decisions || [], user) } : denied_());
      default:        return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

// ---------- people ----------

function auth_(key) {
  if (!key || typeof key !== 'string' || key.length < 20) return null;
  const h = hash_(key);
  const hit = rows_(sheetOf_(TAB.users)).find(r => r.key_hash === h && r.status === 'active');
  return hit ? { name: String(hit.name), role: String(hit.role) } : null;
}

function members_() {
  return rows_(sheetOf_(TAB.users)).map(r => ({
    name: String(r.name), role: String(r.role), status: String(r.status),
    joined_at: String(r.joined_at || ''), invite_expires: String(r.invite_expires || ''),
  }));
}

/** Create or refresh an invite. Re-inviting someone disconnects their old phone. */
function invite_(name, role) {
  name = String(name || '').trim();
  if (!/^[A-Za-z][A-Za-z .'-]{0,29}$/.test(name)) throw new Error('Use a short name, letters only');
  if (!['admin', 'team', 'mom', 'dad'].includes(role)) throw new Error('Bad role');
  const code = String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 1000000).padStart(6, '0');
  const expires = new Date(Date.now() + INVITE_HOURS * 3600 * 1000).toISOString();
  withUserRow_(name, (row, isNew) => {
    row.role = isNew ? role : (row.role === 'admin' ? 'admin' : role);
    row.key_hash = '';
    row.status = 'invited';
    row.invite_hash = hash_(code);
    row.invite_expires = expires;
    row.invite_attempts = 0;
  });
  return { name, code, expires };
}

function join_(req) {
  const name = String(req.name || '').trim();
  const code = String(req.code || '').trim();
  if (!name || !/^\d{6}$/.test(code)) return { ok: false, error: 'Enter the 6-digit code' };
  let result;
  withUserRow_(name, (row, isNew) => {
    if (isNew || row.status !== 'invited') { result = { ok: false, error: 'This invite was already used or replaced. Ask Hari for a new one.' }; return false; }
    if (new Date(row.invite_expires) < new Date()) { result = { ok: false, error: 'This invite has expired. Ask Hari for a new one.' }; return false; }
    if (Number(row.invite_attempts) >= MAX_CODE_TRIES) { result = { ok: false, error: 'Too many wrong tries. Ask Hari for a new invite.' }; return false; }
    if (hash_(code) !== row.invite_hash) {
      row.invite_attempts = Number(row.invite_attempts || 0) + 1;
      const left = MAX_CODE_TRIES - row.invite_attempts;
      result = { ok: false, error: left > 0 ? `Wrong code. ${left} tries left.` : 'Too many wrong tries. Ask Hari for a new invite.' };
      return true;
    }
    const key = newKey_();
    row.key_hash = hash_(key);
    row.status = 'active';
    row.invite_hash = '';
    row.invite_expires = '';
    row.invite_attempts = 0;
    row.joined_at = new Date().toISOString();
    result = { ok: true, key, user: String(row.name), role: String(row.role) };
    return true;
  }, false);
  if (result.ok) result.config = config_({ name: result.user, role: result.role });
  return result;
}

function remove_(name, admin) {
  name = String(name || '').trim();
  if (name.toLowerCase() === admin.name.toLowerCase()) throw new Error("You can't remove yourself");
  let found = false;
  withUserRow_(name, (row, isNew) => {
    if (isNew) return false;
    found = true;
    row.key_hash = '';
    row.status = 'removed';
    row.invite_hash = '';
    row.invite_expires = '';
    return true;
  }, false);
  if (!found) throw new Error('No such person');
  return { name };
}

/** Run fn on the Users row for name (case-insensitive). fn returns false to skip writing. */
function withUserRow_(name, fn, createIfMissing = true) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetOf_(TAB.users);
    const values = sh.getDataRange().getValues();
    const head = values[0];
    let idx = values.findIndex((r, i) => i > 0 && String(r[0]).toLowerCase() === name.toLowerCase());
    const isNew = idx < 0;
    if (isNew && !createIfMissing) {
      fn({}, true);
      return;
    }
    const row = isNew ? { name } : Object.fromEntries(head.map((h, i) => [h, values[idx][i]]));
    if (fn(row, isNew) === false) return;
    const out = USER_COLS.map(c => row[c] ?? '');
    if (isNew) sh.getRange(sh.getLastRow() + 1, 1, 1, USER_COLS.length).setValues([out]);
    else sh.getRange(idx + 1, 1, 1, USER_COLS.length).setValues([out]);
  } finally {
    lock.releaseLock();
  }
}

// ---------- entries ----------

function config_(user) {
  const team = TEAM.includes(user.role);
  const cats = rows_(sheetOf_(TAB.cats))
    .filter(r => team || r.account === 'mom')
    .map(r => ({
      account: r.account, type: r.type, name: String(r.name), top: r.top === 'yes',
      subs: String(r.subs || '').split(',').map(s => s.trim()).filter(Boolean),
      sub_required: r.sub_required === 'yes', hint: String(r.hint || ''),
    }));
  const fixed = team ? rows_(sheetOf_(TAB.fixed)).map(r => ({
    account: r.account, name: String(r.name), category: String(r.category), sub: String(r.sub || ''),
    amount: Number(r.amount) || 0, per_unit: Number(r.per_unit) || 0, unit: String(r.unit || ''), typical: Number(r.typical) || 0,
    months: r.months || 'all', paid_by_me: r.paid_by_me === 'yes',
  })) : [];
  return { categories: cats, fixed };
}

function visible_(r, user) {
  if (TEAM.includes(user.role)) return true;
  if (r.account !== 'mom') return false;
  if (user.role === 'dad') return r.pot === 'dad' || (r.pot === 'mom' && !r.private); // only Dad-and-Mom entries
  return true;
}

/** Entries for one month (YYYY-MM) plus each pot's carried-forward balance before that month. */
function list_(month, user) {
  if (!/^\d{4}-\d{2}$/.test(month || '')) throw new Error('month must be YYYY-MM');
  const all = rows_(sheetOf_(TAB.tx))
    .filter(r => r.deleted !== true && r.deleted !== 'TRUE')
    .map(clean_)
    .filter(r => visible_(r, user));
  const pots = user.role === 'dad' ? ['dad'] : ['team', 'dad'];
  const carry = Object.fromEntries(pots.map(p => [p, 0]));
  const entries = [];
  all.forEach(r => {
    const m = r.date.slice(0, 7);
    if (m === month) entries.push(r);
    else if (m < month && r.account === 'mom' && r.pot in carry) {
      if (r.type === 'in') carry[r.pot] += r.amount;
      else if (!r.paid_by_me) carry[r.pot] -= r.amount;
    }
  });
  Object.keys(carry).forEach(p => { carry[p] = Math.round(carry[p] * 100) / 100; });
  entries.sort((a, b) => (b.date + b.created_at).localeCompare(a.date + a.created_at));
  return { month, carry, entries };
}

/** Insert or update by id (client generates ids, so retries from the offline queue are safe). */
function save_(entries, user) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetOf_(TAB.tx);
    const last = sh.getLastRow();
    const existing = last > 1 ? sh.getRange(2, 1, last - 1, TX_COLS.length).getValues() : [];
    const rowOf = new Map(existing.map((r, i) => [String(r[0]), i]));
    const roles = Object.fromEntries(rows_(sheetOf_(TAB.users)).map(r => [String(r.name), String(r.role)]));
    const col = c => TX_COLS.indexOf(c);
    const now = new Date().toISOString();
    const appends = new Map();
    const saved = [];

    entries.forEach(e => {
      const v = validate_(e, user);
      if (appends.has(v.id)) {
        const prev = appends.get(v.id);
        appends.set(v.id, toRow_(v, prev[col('logged_by')], prev[col('created_at')], now, prev[col('pot')]));
      } else if (rowOf.has(v.id)) {
        const i = rowOf.get(v.id);
        const old = existing[i];
        if (!canEdit_(user, String(old[col('logged_by')]), roles)) throw new Error('You can only change your own entries');
        const row = toRow_(v, old[col('logged_by')], old[col('created_at')], now, old[col('pot')] || 'team');
        sh.getRange(i + 2, 1, 1, TX_COLS.length).setValues([row]);
      } else {
        appends.set(v.id, toRow_(v, user.name, v.created_at || now, now, potFor_(user.role)));
      }
      saved.push(v.id);
    });

    if (appends.size) {
      const rows = [...appends.values()];
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, TX_COLS.length).setValues(rows);
    }
    return saved;
  } finally {
    lock.releaseLock();
  }
}

function canEdit_(user, loggedBy, roles) {
  if (user.role === 'admin' || loggedBy === user.name) return true;
  return user.role === 'team' && TEAM.includes(roles[loggedBy]);
}

function potFor_(role) {
  return TEAM.includes(role) ? 'team' : role;
}

/** All entries in a month range plus each pot's balance carried into the first month (team only). */
function export_(from, to, user) {
  if (!/^\d{4}-\d{2}$/.test(from || '') || !/^\d{4}-\d{2}$/.test(to || '') || from > to) throw new Error('from/to must be YYYY-MM');
  const all = rows_(sheetOf_(TAB.tx))
    .filter(r => r.deleted !== true && r.deleted !== 'TRUE')
    .map(clean_)
    .filter(r => visible_(r, user));
  const carry = { team: 0, dad: 0 };
  const entries = [];
  all.forEach(r => {
    const m = r.date.slice(0, 7);
    if (m >= from && m <= to) entries.push(r);
    else if (m < from && r.account === 'mom' && r.pot in carry) {
      if (r.type === 'in') carry[r.pot] += r.amount;
      else if (!r.paid_by_me) carry[r.pot] -= r.amount;
    }
  });
  Object.keys(carry).forEach(p => { carry[p] = Math.round(carry[p] * 100) / 100; });
  entries.sort((a, b) => (a.date + a.created_at).localeCompare(b.date + b.created_at));
  return { from, to, carry, entries, config: config_(user) };
}

/** Store the monthly summary Mom sees (replaces an earlier one for the same month). */
function publishSummary_(summary, user) {
  if (!summary || !/^\d{4}-\d{2}$/.test(summary.month || '') || !/^\d{4}-\d{2}$/.test(summary.for_month || '')) {
    throw new Error('summary needs month and for_month');
  }
  const data = JSON.stringify(summary);
  if (data.length > 45000) throw new Error('summary too large');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetOf_(TAB.summaries);
    sh.getRange('A:B').setNumberFormat('@');
    const values = sh.getDataRange().getValues();
    const idx = values.findIndex((r, i) => i > 0 && dateStr_(r[0]).slice(0, 7) === summary.month);
    const row = [summary.month, summary.for_month, data, new Date().toISOString(), user.name];
    if (idx > 0) sh.getRange(idx + 1, 1, 1, SUMMARY_COLS.length).setValues([row]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, SUMMARY_COLS.length).setValues([row]);
    return { month: summary.month };
  } finally {
    lock.releaseLock();
  }
}

/** Latest published summary (or a given month). Dad gets only his own part. */
function summary_(month, user) {
  const rows = rows_(sheetOf_(TAB.summaries))
    .map(r => ({ month: dateStr_(r.month).slice(0, 7), data: String(r.data), published_at: String(r.published_at) }))
    .filter(r => !month || r.month === month)
    .sort((a, b) => b.month.localeCompare(a.month) || b.published_at.localeCompare(a.published_at));
  if (!rows.length) return null;
  const s = JSON.parse(rows[0].data);
  s.published_at = rows[0].published_at;
  if (user.role === 'dad') {
    return { month: s.month, for_month: s.for_month, published_at: s.published_at, pots: { dad: s.pots && s.pots.dad } };
  }
  return s;
}

function archiveAll_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetOf_(TAB.tx);
    const n = sh.getLastRow() - 1;
    if (n < 1) return 0;
    const rows = sh.getRange(2, 1, n, TX_COLS.length).getValues();
    const ar = sheetOf_(TAB.archive);
    ar.getRange(ar.getLastRow() + 1, 1, n, TX_COLS.length).setValues(rows);
    sh.deleteRows(2, n);
    return n;
  } finally {
    lock.releaseLock();
  }
}

// ---------- helpers ----------

function validate_(e, user) {
  const id = String(e.id || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) throw new Error('Bad id');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date || '')) throw new Error('Bad date');
  if (!['mom', 'us'].includes(e.account)) throw new Error('Bad account');
  if (!['in', 'out'].includes(e.type)) throw new Error('Bad type');
  const team = TEAM.includes(user.role);
  if (!team && e.account !== 'mom') throw new Error('Not allowed');
  const amount = Number(e.amount);
  if (!(amount > 0) || amount > 10000000) throw new Error('Bad amount');
  return {
    id, date: e.date, account: e.account, type: e.type, amount: Math.round(amount * 100) / 100,
    category: String(e.category || 'Other').slice(0, 60),
    sub: String(e.sub || '').slice(0, 60),
    note: String(e.note || '').slice(0, 200),
    mode: e.mode === 'cash' ? 'cash' : 'upi',
    paid_by_me: team && e.account === 'mom' && e.type === 'out' && e.paid_by_me === true,
    private: e.account === 'mom' && user.role !== 'dad' && e.private === true,
    deleted: e.deleted === true,
    created_at: e.created_at,
  };
}

function toRow_(v, loggedBy, createdAt, updatedAt, pot) {
  return [v.id, v.date, v.account, v.type, v.amount, v.category, v.note, v.mode,
          v.paid_by_me, loggedBy, createdAt, updatedAt, v.deleted, v.private, v.account === 'mom' ? pot : '', v.sub];
}

function clean_(r) {
  const date = r.date instanceof Date
    ? Utilities.formatDate(r.date, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : String(r.date);
  const bool = x => x === true || x === 'TRUE';
  return {
    id: String(r.id), date, account: r.account, type: r.type, amount: Number(r.amount),
    category: String(r.category), sub: String(r.sub || ''), note: String(r.note || ''), mode: r.mode,
    paid_by_me: bool(r.paid_by_me), private: bool(r.private),
    pot: r.account === 'mom' ? (r.pot || 'team') : '',
    logged_by: String(r.logged_by), created_at: String(r.created_at),
  };
}

function denied_() {
  return { ok: false, error: 'Only Hari can do that' };
}

function sheetOf_(name) {
  return SpreadsheetApp.getActive().getSheetByName(name);
}

function rows_(sh) {
  const values = sh.getDataRange().getValues();
  const head = values.shift();
  return values.filter(r => r.some(c => c !== '')).map(r =>
    Object.fromEntries(head.map((h, i) => [h, r[i]])));
}

function sheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) setHeader_(sh, headers);
  return sh;
}

function setHeader_(sh, headers) {
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function newKey_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- weekly reminder (time-driven trigger) ----------

function sendFridayReminder() {
  const to = Session.getEffectiveUser().getEmail();
  const tz = 'Asia/Kolkata';
  const today = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy');
  let pendingCount = 0;
  try { pendingCount = reviewList_().length; } catch (e) { /* tab may not exist yet */ }
  const subject = `House Ledger — Friday check (${pendingCount} to review, ${today})`;
  const body = [
    'Hi Hari,',
    '',
    `Pending UPI alerts awaiting review: ${pendingCount}`,
    '',
    'Quick Friday check:',
    '1. Ask Antigravity to run reconcile-upi to clear the pending list and teach new rules.',
    '2. Tag any UPI Lite top-ups or cash withdrawals with a one-line note.',
    '3. Check with Harini that her spends and any Mom-house entries are logged.',
    '4. Quick glance at "Other" so it stays small before month end.',
    '',
    'Open House Ledger: https://hari1405.github.io/house-ledger/',
    '',
    '(Automated weekly reminder from your House Ledger Apps Script)',
  ].join('\n');
  MailApp.sendEmail({ to, subject, body });
}

function setupWeeklyReminderTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendFridayReminder')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendFridayReminder')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(9)
    .inTimezone('Asia/Kolkata')
    .create();
}

// ---------- automated UPI / bank alert ingestion & learning rules ----------

function seedRules_() {
  const today = '2026-12-21';
  // [pattern, mode, account, type, category, sub, note_template, min_amt, max_amt, hits, source, last_seen]
  return [
    ['JEYARAM MEDICALS', 'auto', 'mom', 'out', 'Medicines', '', 'Jeyaram Medicals', '', '', 0, 'seed', today],
    ['TNPDCL', 'auto', 'mom', 'out', 'Bills', 'Electricity', 'EB — TNPDCL', '', '', 0, 'seed', today],
    ['Tamil Nadu Power', 'auto', 'mom', 'out', 'Bills', 'Electricity', 'EB — TNPDCL', '', '', 0, 'seed', today],
    ['HP PAY', 'auto', 'us', 'out', 'Bills', 'Gas', 'Domestic House Gas Supply (HP Pay)', '', '', 0, 'seed', today],
    ['NOBROKER', 'auto', 'us', 'out', 'Rent', '', 'Maintenance — NoBroker (part of Hyderabad rent)', 2400, 2600, 0, 'seed', today],
    ['YOUTUBE', 'auto', 'us', 'out', 'Subscriptions', 'YouTube', 'YouTube subscription', '', '', 0, 'seed', today],
    ['SUN TV NETWORK', 'auto', 'us', 'out', 'Subscriptions', 'Other', 'Sun NXT', '', '', 0, 'seed', today],
    ['SUDHA REDDY', 'auto', 'us', 'out', 'Transport', 'Petrol', 'Petrol for Midhun — borne by us', '', '', 0, 'seed', today],
    ['ICCL GROWW', 'auto', 'us', 'out', 'Savings and insurance', 'Investment', 'Groww autopay', '', '', 0, 'seed', today],
    ['TGSPDCL', 'auto', 'us', 'out', 'Bills', 'Electricity', 'EB Hyderabad (TGSPDCL)', '', '', 0, 'seed', today],
    ['Southern Power', 'auto', 'us', 'out', 'Bills', 'Electricity', 'EB Hyderabad (TGSPDCL)', '', '', 0, 'seed', today],
    ['JIO MOBILITY', 'auto', 'us', 'out', 'Bills', 'Mobile', 'Jio Mobility Postpaid', '', '', 0, 'seed', today],
    ['PLAYO', 'auto', 'us', 'out', 'Fun and travel', 'Entertainment', 'Playo — badminton', '', '', 0, 'seed', today],
    // Always-review ambiguous merchants (require human confirmation)
    ['AMAZON PAY', 'review', 'us', 'out', 'Groceries and milk', 'Groceries', 'Amazon Pay — verify Mom vs Us', '', '', 0, 'seed', today],
    ['URBAN COMPANY', 'review', 'us', 'out', 'Shopping', 'Home items', 'Urban Company — verify Hyd vs Chennai', '', '', 0, 'seed', today],
    ['SWIGGY', 'review', 'us', 'out', 'Food outside', 'Delivery', 'Swiggy — verify Instamart vs food', '', '', 0, 'seed', today],
    ['SAHAJ MARG', 'review', 'mom', 'out', 'Family and giving', 'Mission', 'Split ₹10k = ₹9k Mom + ₹1k Us', '', '', 0, 'seed', today],
    ['ATRIA CONVERGENCE', 'review', 'us', 'out', 'Bills', 'Wi-Fi', 'ACT — verify Hyd vs Chennai prepaid', '', '', 0, 'seed', today],
  ];
}

function dateStr_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Kolkata', 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

function reviewList_() {
  const sh = sheetOf_(TAB.review);
  if (!sh || sh.getLastRow() < 2) return [];
  return rows_(sh).filter(r => String(r.status || 'pending') === 'pending').map(r => ({
    id: String(r.id),
    email_id: String(r.email_id || ''),
    date: dateStr_(r.date),
    time: String(r.time || ''),
    bank: String(r.bank || ''),
    acct: String(r.acct || ''),
    channel: String(r.channel || ''),
    type: String(r.type || 'out'),
    amount: Number(r.amount || 0),
    payee: String(r.payee || ''),
    rrn: String(r.rrn || ''),
    guess_account: String(r.guess_account || ''),
    guess_category: String(r.guess_category || ''),
    guess_sub: String(r.guess_sub || ''),
    reason: String(r.reason || ''),
    raw_snippet: String(r.raw_snippet || ''),
  }));
}

function rulesList_() {
  const sh = sheetOf_(TAB.rules);
  if (!sh || sh.getLastRow() < 2) return [];
  return rows_(sh).map(r => ({
    pattern: String(r.pattern || ''),
    mode: String(r.mode || 'auto'),
    account: String(r.account || ''),
    type: String(r.type || 'out'),
    category: String(r.category || ''),
    sub: String(r.sub || ''),
    note_template: String(r.note_template || ''),
    min_amt: r.min_amt === '' ? '' : Number(r.min_amt),
    max_amt: r.max_amt === '' ? '' : Number(r.max_amt),
    hits: Number(r.hits || 0),
    source: String(r.source || ''),
    last_seen: dateStr_(r.last_seen),
  }));
}

function upsertRule_(rule) {
  const sh = sheetOf_(TAB.rules);
  const pat = String(rule.pattern || '').trim();
  if (!pat) return false;
  const vals = sh.getDataRange().getValues();
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const rowData = [
    pat,
    ['auto', 'review', 'ignore'].includes(rule.mode) ? rule.mode : 'auto',
    rule.account || '',
    rule.type || 'out',
    rule.category || '',
    rule.sub || '',
    rule.note_template || pat,
    rule.min_amt === undefined || rule.min_amt === '' ? '' : Number(rule.min_amt),
    rule.max_amt === undefined || rule.max_amt === '' ? '' : Number(rule.max_amt),
    Number(rule.hits || 1),
    rule.source || 'learned',
    today,
  ];
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toLowerCase() === pat.toLowerCase()) {
      rowData[9] = Number(vals[i][9] || 0) + 1;
      sh.getRange(i + 1, 1, 1, RULES_COLS.length).setValues([rowData]);
      return true;
    }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, RULES_COLS.length).setValues([rowData]);
  return true;
}

function reviewResolve_(decisions, user) {
  if (!Array.isArray(decisions)) throw new Error('decisions must be a list');
  const revSh = sheetOf_(TAB.review);
  const revVals = revSh.getDataRange().getValues();
  const head = revVals[0];
  const col = n => head.indexOf(n);
  const cId = col('id'), cStatus = col('status'), cNote = col('resolved_note');
  const toSave = [];
  let approved = 0, ignored = 0, rulesLearned = 0;

  decisions.forEach(d => {
    const id = String(d.id || '');
    const rowIdx = revVals.findIndex((r, i) => i > 0 && String(r[cId]) === id);
    if (rowIdx < 0) return;
    const r = revVals[rowIdx];
    const action = d.action === 'ignore' ? 'ignore' : 'approve';
    if (action === 'approve') {
      const entries = Array.isArray(d.entries) && d.entries.length ? d.entries : [{
        id: id,
        date: dateStr_(r[col('date')]),
        account: d.account || String(r[col('guess_account')] || 'us'),
        type: d.type || String(r[col('type')] || 'out'),
        amount: d.amount !== undefined ? Number(d.amount) : Number(r[col('amount')]),
        category: d.category || String(r[col('guess_category')] || 'Other'),
        sub: d.sub !== undefined ? String(d.sub) : String(r[col('guess_sub')] || ''),
        note: d.note !== undefined ? String(d.note) : String(r[col('payee')] || ''),
        mode: String(r[col('channel')]).toLowerCase() === 'cash' ? 'cash' : 'upi',
        paid_by_me: !!d.paid_by_me,
      }];
      entries.forEach(e => toSave.push(e));
      revSh.getRange(rowIdx + 1, cStatus + 1).setValue('approved');
      approved++;
    } else {
      revSh.getRange(rowIdx + 1, cStatus + 1).setValue('ignored');
      ignored++;
    }
    if (d.resolved_note || d.note) revSh.getRange(rowIdx + 1, cNote + 1).setValue(String(d.resolved_note || d.note));
    if (d.rule && d.rule.pattern) {
      if (upsertRule_(d.rule)) rulesLearned++;
    }
  });

  if (toSave.length) save_(toSave, user);
  return { approved, ignored, rules_learned: rulesLearned, saved_count: toSave.length };
}

function stripHtml_(html) {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/[ \t]+/g, ' ')
    .replace(/\n\s*\n+/g, '\n')
    .trim();
}

function parseUbiAlert_(text) {
  if (!/Payee Name|Transaction ID\/RRN/i.test(text)) return null;
  const pick = re => { const m = text.match(re); return m ? m[1].trim() : ''; };
  const status = pick(/Transaction Status\s*:\s*([^\n]+)/i);
  if (status && !/success/i.test(status)) return null;
  const amtRaw = pick(/Amount\s*:\s*(?:Rs\.?|INR|₹)?\s*([\d,]+\.\d{2}|[\d,]+)/i);
  const amount = Number(amtRaw.replace(/,/g, ''));
  if (!(amount > 0)) return null;
  const dt = pick(/Date and Time\s*:\s*(\d{2})-(\d{2})-(\d{4})/i);
  const dtFull = text.match(/Date and Time\s*:\s*(\d{2})-(\d{2})-(\d{4})\s+(\d{2}:\d{2}:\d{2})/i);
  const date = dtFull ? `${dtFull[3]}-${dtFull[2]}-${dtFull[1]}` : (dt ? dt : '');
  const time = dtFull ? dtFull[4] : '';
  const payee = pick(/Payee Name\s*:\s*([^\n]+)/i);
  const rrn = pick(/Transaction ID\/RRN\s*:\s*([A-Za-z0-9]+)/i);
  const channel = pick(/Channel\s*:\s*([^\n]+)/i) || 'UPI';
  const acct = pick(/Debit Account Number\s*:\s*\*?(\d{4})/i) || pick(/Credit Account Number\s*:\s*\*?(\d{4})/i);
  const type = /credit(?:ed)?\s+to|received|fund transfer.*credit/i.test(text) && !/debit account number/i.test(text) ? 'in' : 'out';
  return { bank: 'UBI', acct, channel: channel.toUpperCase(), type, amount, payee, rrn, date, time, snippet: `${type === 'out' ? 'Debit' : 'Credit'} ₹${amount} ${payee} (${channel})`.slice(0, 160) };
}

function parseHdfcAlert_(subject, text) {
  const combined = `${subject}\n${text}`;
  const mAmt = combined.match(/(?:Rs\.?|INR|₹)\s*([\d,]+\.\d{2}|[\d,]+)\s+(?:is\s+|has been\s+)?(debited|credited)/i);
  if (!mAmt) return null;
  const amount = Number(mAmt[1].replace(/,/g, ''));
  if (!(amount > 0)) return null;
  const type = /credit/i.test(mAmt[2]) ? 'in' : 'out';
  const channel = /debit card/i.test(combined) ? 'DEBIT_CARD' : (/credit card/i.test(combined) ? 'CREDIT_CARD' : (/upi/i.test(combined) ? 'UPI' : 'NETBANKING'));
  const mAcct = combined.match(/(?:ending|a\/c|account)\s*(?:\*{1,4}|x{1,4})?\s*(\d{4})/i);
  const mMerch = text.match(/towards\s+VPA\s+[^\s(]+\s*\(([^)]+)\)/i)
    || text.match(/towards\s+VPA\s+([^\s]+@[^\s.,]+)/i)
    || text.match(/\bat\s+([A-Za-z0-9 .&'_\-\/]+?)\s+on\s+\d{1,2}\s+[A-Za-z]{3}/i)
    || text.match(/\bto\s+(?:VPA\s+)?([A-Za-z0-9 .&'_\-@\/]+?)\s+on\s+\d{1,2}/i);
  const mDate = text.match(/\bon\s+(\d{1,2})[\s\-]+([A-Za-z]{3}|\d{2}),?\s+(\d{2,4})(?:\s+at\s+(\d{2}:\d{2}:\d{2}))?/i);
  const months = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06', jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12' };
  const mo = mDate ? (/^\d{2}$/.test(mDate[2]) ? mDate[2] : (months[mDate[2].toLowerCase()] || '01')) : '01';
  const yr = mDate ? (mDate[3].length === 2 ? '20' + mDate[3] : mDate[3]) : '';
  const date = mDate ? `${yr}-${mo}-${String(mDate[1]).padStart(2, '0')}` : '';
  const time = mDate && mDate[4] ? mDate[4] : '';
  const mRrn = text.match(/(?:Ref(?:erence)?\s*(?:No|Number|#)?|RRN|UTR)\s*[:.]?\s*([A-Za-z0-9]{8,20})/i);
  const payee = mMerch ? mMerch[1].trim() : '';
  return { bank: 'HDFC', acct: mAcct ? mAcct[1] : '', channel, type, amount, payee, rrn: mRrn ? mRrn[1] : '', date, time, snippet: `${mAmt[0]} ${payee ? 'at ' + payee : ''}`.slice(0, 160) };
}

function matchRule_(tx, rules) {
  const hay = String(tx.payee || '').toUpperCase();
  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    if (!r.pattern) continue;
    if (r.type && r.type !== tx.type) continue;
    if (r.min_amt !== '' && tx.amount < Number(r.min_amt)) continue;
    if (r.max_amt !== '' && tx.amount > Number(r.max_amt)) continue;
    const hit = r.pattern.startsWith('re:')
      ? new RegExp(r.pattern.slice(3), 'i').test(hay)
      : hay.includes(r.pattern.toUpperCase());
    if (hit) return r;
  }
  return null;
}

function hasSoftDuplicate_(txRows, tx) {
  const target = new Date(tx.date + 'T00:00:00Z').getTime();
  return txRows.some(e => {
    if (String(e.deleted).toUpperCase() === 'TRUE') return false;
    if (String(e.id) === tx.id) return true;
    if (String(e.type) !== tx.type) return false;
    if (Math.abs(Number(e.amount) - tx.amount) >= 1) return false;
    const dt = new Date(dateStr_(e.date) + 'T00:00:00Z').getTime();
    return Math.abs(dt - target) <= 86400000;
  });
}

function processUpiAlerts() {
  ensureSchema_(false);
  const props = PropertiesService.getScriptProperties();
  const seen = new Set(JSON.parse(props.getProperty('upi_processed_ids') || '[]'));
  const threads = GmailApp.search(`label:"${UPI_LABEL}" newer_than:7d`, 0, 50);
  const rules = rulesList_();
  const txRows = rows_(sheetOf_(TAB.tx));
  const revSh = sheetOf_(TAB.review);
  const revIds = new Set(rows_(revSh).map(r => String(r.id)));
  const autoSave = [];
  const toQueue = [];
  const newSeen = [];

  threads.forEach(th => th.getMessages().forEach(msg => {
    const mid = msg.getId();
    if (seen.has(mid)) return;
    newSeen.push(mid);
    const from = msg.getFrom() || '';
    const subject = msg.getSubject() || '';
    const body = stripHtml_(msg.getBody() || msg.getPlainBody() || '');
    const parsed = /ubi\.bank\.in|union\s*bank/i.test(from + body)
      ? parseUbiAlert_(body)
      : (/hdfc/i.test(from + subject + body) ? parseHdfcAlert_(subject, body) : null);
    if (!parsed) return;
    if (!parsed.date) parsed.date = Utilities.formatDate(msg.getDate(), 'Asia/Kolkata', 'yyyy-MM-dd');
    if (!parsed.time) parsed.time = Utilities.formatDate(msg.getDate(), 'Asia/Kolkata', 'HH:mm:ss');
    const id = 'em-' + (parsed.rrn || mid).replace(/[^A-Za-z0-9_-]/g, '').slice(0, 56);
    if (revIds.has(id) || hasSoftDuplicate_(txRows, { ...parsed, id })) return;

    const rule = matchRule_(parsed, rules);
    if (rule && rule.mode === 'ignore') return;
    if (rule && rule.mode === 'auto') {
      autoSave.push({
        id, date: parsed.date, account: rule.account, type: parsed.type, amount: parsed.amount,
        category: rule.category, sub: rule.sub || '', note: rule.note_template || parsed.payee,
        mode: 'upi', paid_by_me: false,
      });
      upsertRule_({ ...rule, hits: rule.hits }); // bumps hit count & last_seen
      return;
    }
    toQueue.push([
      id, mid, parsed.date, parsed.time, parsed.bank, parsed.acct, parsed.channel,
      parsed.type, parsed.amount, parsed.payee, parsed.rrn,
      rule ? rule.account : '', rule ? rule.category : '', rule ? rule.sub : '',
      rule ? 'always_review' : (parsed.payee ? 'unknown_payee' : 'no_payee'),
      'pending', '', parsed.snippet,
    ]);
    revIds.add(id);
  }));

  if (autoSave.length) save_(autoSave, { name: 'Auto', role: 'team' });
  if (toQueue.length) revSh.getRange(revSh.getLastRow() + 1, 1, toQueue.length, REVIEW_COLS.length).setValues(toQueue);
  if (newSeen.length) {
    const merged = [...seen, ...newSeen].slice(-500);
    props.setProperty('upi_processed_ids', JSON.stringify(merged));
  }
  return { processed: newSeen.length, auto_saved: autoSave.length, queued: toQueue.length };
}

function setupUpiAlertTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processUpiAlerts')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processUpiAlerts')
    .timeBased()
    .everyDays(1)
    .atHour(22)
    .inTimezone('Asia/Kolkata')
    .create();
}
