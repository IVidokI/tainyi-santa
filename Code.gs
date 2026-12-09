// Таємний Санта ПСХ — бекенд (Google Apps Script, прив'язаний до Google-таблиці).
//
// Дві стадії (визначаються наявністю аркуша «Пари»):
//   1) Реєстрація — людина сканує QR, обирає себе й підтверджує участь.
//   2) Гра — адміністратор закриває реєстрацію (кнопка на ?admin=1 або startGame()),
//      пари розподіляються ЛИШЕ між тими, хто підтвердив участь.
//
// Аркуші:
//   «Учасники» — колонка A: ПІБ (з рядка 2, рядок 1 — заголовок). Кого запрошено.
//   «Участь»   — створюється автоматично: A ПІБ | B Підтверджено | C Ключ пристрою
//   «Реєстрація» — зведення для адміністратора: увесь список «Учасників» + хто підтвердив (оновлюється сама)
//   «Пари»     — створюється при старті гри:
//                A Санта | B Кому дарує | C Токен | D–H Факти 1–5 | I Спроби | J Статус | K Здогадки | L Оновлено | M Номер | N Ключ пристрою | O Вхід
//
// Розподіл — один випадковий цикл (A→B→C→…→A): ніхто не витягне себе,
// кожен має рівно одного Санту і дарує рівно одній людині.
//
// Усі запити — POST з JSON у тілі (Content-Type: text/plain, щоб не було CORS preflight).

var SHEET_PEOPLE_ = 'Учасники';
var SHEET_JOIN_ = 'Участь';
var SHEET_PAIRS_ = 'Пари';
var SHEET_STATUS_ = 'Реєстрація';
var MIN_PEOPLE_ = 3;
var MAX_ATTEMPTS_ = 3;
var FACT_MAX_LEN_ = 300;
var COL_ = { GIVER: 0, RECIPIENT: 1, TOKEN: 2, FACTS: 3, ATTEMPTS: 8, STATUS: 9, GUESSES: 10, UPDATED: 11, NUM: 12, KEY: 13, LOGINAT: 14 };

// Дії, що лише читають, не беруть замок — інакше при масовому скануванні QR запити стають у чергу.
var READ_ONLY_ = { list: 1, joinStatus: 1, open: 1, admin: 1 };

function doPost(e) {
  var lock = null;
  try {
    var data = JSON.parse(e.postData.contents);
    if (!READ_ONLY_[data.action]) { lock = LockService.getScriptLock(); lock.waitLock(30000); }
    switch (data.action) {
      case 'list':       return out_(list_());
      case 'join':       return out_(join_(data));
      case 'joinStatus': return out_(joinStatus_(data));
      case 'leave':      return out_(leave_(data));
      case 'login':      return out_(login_(data));
      case 'saveFacts':  return out_(saveFacts_(data));
      case 'open':       return out_(open_(data));
      case 'guess':      return out_(guess_(data));
      case 'admin':      return out_(admin_(data));
      case 'adminStart': return out_(adminStart_(data));
      default:           return out_({ status: 'error', message: 'Невідома дія' });
    }
  } catch (err) {
    return out_({ status: 'error', message: String(err && err.message || err) });
  } finally {
    if (lock) lock.releaseLock();
  }
}

function doGet() {
  return out_({ status: 'ok', message: 'Таємний Санта ПСХ' });
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- допоміжне ----------

function norm_(s) {
  return String(s || '').replace(/[ʼ’`']/g, "'").replace(/ё/gi, 'е').replace(/\s+/g, ' ').trim().toLowerCase();
}

function sortNames_(names) {
  return names.sort(function (a, b) { return a.localeCompare(b, 'uk'); });
}

function sheet_(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

// Імена з аркуша «Учасники» в тому порядку, як їх записано.
function rawNames_() {
  var sh = sheet_(SHEET_PEOPLE_);
  if (!sh) throw new Error('Немає аркуша «' + SHEET_PEOPLE_ + '»');
  var seen = {}, names = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    var n = String(r[0] || '').replace(/\s+/g, ' ').trim();
    if (n && !seen[norm_(n)]) { seen[norm_(n)] = true; names.push(n); }
  });
  return names;
}

function listNames_() {
  return sortNames_(rawNames_());
}

// Аркуш «Реєстрація»: увесь список «Учасників» і поруч — чи підтвердив участь (зелений/червоний).
// Оновлюється сам при кожному підтвердженні/скасуванні; вручну — refreshRegistrationSheet().
function refreshStatusSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_STATUS_), fresh = !sh;
  if (fresh) sh = ss.insertSheet(SHEET_STATUS_);
  var at = {};
  var js = sheet_(SHEET_JOIN_);
  if (js) js.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0] && r[2]) at[norm_(r[0])] = r[1]; });
  var rows = rawNames_().map(function (n) {
    var t = at[norm_(n)];
    return [n, t ? '✓ підтвердив' : 'ні', t || ''];
  });
  var yes = rows.filter(function (r) { return r[1] !== 'ні'; }).length;
  sh.clear();
  sh.getRange(1, 1, 1, 3).setValues([['ПІБ', 'Реєстрація', 'Коли підтвердив']]);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  sh.getRange(1, 5, 2, 2).setValues([['Підтвердили', yes], ['Не підтвердили', rows.length - yes]]);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 3).setValues(rows);
    sh.getRange(2, 3, rows.length, 1).setNumberFormat('dd.MM.yyyy HH:mm');
    sh.getRange(2, 1, rows.length, 3).setBackgrounds(rows.map(function (r) {
      var c = r[1] === 'ні' ? '#fde8e8' : '#e4f4ea';
      return [c, c, c];
    }));
  }
  if (fresh) {
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 330); sh.setColumnWidth(2, 130); sh.setColumnWidth(3, 140); sh.setColumnWidth(5, 130);
  }
}

// Збій оновлення аркуша зведення не повинен ламати реєстрацію.
function refreshStatusSafe_() {
  try { refreshStatusSheet_(); } catch (err) { /* зведення — допоміжне */ }
}

function shuffle_(arr) {
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var t = arr[i]; arr[i] = arr[j]; arr[j] = t;
  }
  return arr;
}

function newToken_() {
  var chars = 'abcdefghijkmnpqrstuvwxyz23456789', t = '';
  for (var i = 0; i < 12; i++) t += chars.charAt(Math.floor(Math.random() * chars.length));
  return t;
}

// ---------- стадія 1: реєстрація ----------

// Рядок підтвердження участі для ПІБ: {sh, row, idx} або null.
function findJoin_(name) {
  var sh = sheet_(SHEET_JOIN_);
  if (!sh) return null;
  var rows = sh.getDataRange().getValues();
  var key = norm_(name);
  for (var i = 1; i < rows.length; i++) if (norm_(rows[i][0]) === key) return { sh: sh, row: rows[i], idx: i };
  return null;
}

// Хто підтвердив участь і досі є в «Учасниках»: [{name, at, key}].
function confirmed_() {
  var res = [];
  var sh = sheet_(SHEET_JOIN_);
  if (!sh) return res;
  var byNorm = {};
  listNames_().forEach(function (n) { byNorm[norm_(n)] = n; });
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    var k = norm_(r[0]);
    if (byNorm[k]) { res.push({ name: byNorm[k], at: r[1], key: String(r[2] || '') }); delete byNorm[k]; }
  });
  return res;
}

function list_() {
  var pairs = sheet_(SHEET_PAIRS_);
  if (pairs) {
    var givers = pairs.getDataRange().getValues().slice(1).map(function (r) { return String(r[COL_.GIVER]); });
    return { status: 'ok', phase: 'game', names: sortNames_(givers) };
  }
  return { status: 'ok', phase: 'join', names: listNames_(), confirmed: confirmed_().length };
}

var STARTED_ = { status: 'error', code: 'started', message: 'Реєстрацію вже закрито. Оновіть сторінку.' };

// Підтвердження участі. Ім'я закріплюється за пристроєм (ключ у localStorage).
function join_(d) {
  if (sheet_(SHEET_PAIRS_)) return STARTED_;
  var name = listNames_().filter(function (n) { return norm_(n) === norm_(d.name); })[0];
  if (!name) return { status: 'error', message: 'Не знайшли такого ПІБ у списку. Оберіть себе зі списку.' };
  var f = findJoin_(name);
  var key = f ? String(f.row[2] || '') : '';
  if (key) {
    if (String(d.key || '') !== key) return { status: 'error', code: 'claimed', message: 'Участь під цим ім\'ям уже підтверджена з іншого пристрою. Якщо це ви — зверніться до адміністратора.' };
    return { status: 'ok', name: name, key: key };
  }
  key = newToken_() + newToken_();
  if (f) {
    f.sh.getRange(f.idx + 1, 3).setValue(key);
  } else {
    var sh = sheet_(SHEET_JOIN_);
    if (!sh) {
      sh = SpreadsheetApp.getActiveSpreadsheet().insertSheet(SHEET_JOIN_);
      sh.appendRow(['ПІБ', 'Підтверджено', 'Ключ пристрою']);
    }
    sh.appendRow([name, new Date(), key]);
  }
  refreshStatusSafe_();
  return { status: 'ok', name: name, key: key };
}

function joinStatus_(d) {
  var f = findJoin_(d.name);
  return { status: 'ok', confirmed: !!(f && f.row[2] && String(f.row[2]) === String(d.key || '')) };
}

function leave_(d) {
  if (sheet_(SHEET_PAIRS_)) return STARTED_;
  var f = findJoin_(d.name);
  if (!f || !f.row[2] || String(f.row[2]) !== String(d.key || '')) return { status: 'error', message: 'Скасувати участь можна лише з того пристрою, з якого її підтверджено.' };
  f.sh.deleteRow(f.idx + 1);
  refreshStatusSafe_();
  return { status: 'ok' };
}

// ---------- старт гри ----------

// Створює аркуш «Пари» один раз — із тих, хто підтвердив участь.
function start_() {
  if (sheet_(SHEET_PAIRS_)) return { status: 'error', message: 'Гра вже почалась — пари розподілені.' };
  var people = shuffle_(confirmed_());
  if (people.length < MIN_PEOPLE_) return { status: 'error', message: 'Потрібно щонайменше ' + MIN_PEOPLE_ + ' підтверджені учасники (зараз ' + people.length + ').' };
  var rows = [['Санта', 'Кому дарує', 'Токен', 'Факт 1', 'Факт 2', 'Факт 3', 'Підказка 1', 'Підказка 2', 'Спроби', 'Статус', 'Здогадки', 'Оновлено', 'Номер', 'Ключ пристрою', 'Вхід']];
  var used = {};
  // Номер подарунка — окрема випадкова перестановка 1..N (не пов'язана з ланцюжком розподілу)
  var nums = shuffle_(people.map(function (_, k) { return k + 1; }));
  for (var i = 0; i < people.length; i++) {
    var tok; do { tok = newToken_(); } while (used[tok]); used[tok] = true;
    rows.push([people[i].name, people[(i + 1) % people.length].name, tok, '', '', '', '', '', 0, 'чекає', '', '', nums[i], people[i].key, people[i].at]);
  }
  var sh = SpreadsheetApp.getActiveSpreadsheet().insertSheet(SHEET_PAIRS_);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  return { status: 'ok', count: people.length };
}

// ---------- стадія 2: гра ----------

// Повертає {sh, rows (усі значення), idx (0-based індекс у rows)} для рядка, де колонка col дорівнює value.
function findPair_(col, value, normalize) {
  var sh = sheet_(SHEET_PAIRS_);
  if (!sh || !value) return null;
  var rows = sh.getDataRange().getValues();
  var key = normalize(value);
  for (var i = 1; i < rows.length; i++) if (normalize(rows[i][col]) === key) return { sh: sh, rows: rows, idx: i };
  return null;
}
function findByGiver_(name) { return findPair_(COL_.GIVER, name, norm_); }
function findByToken_(token) { return findPair_(COL_.TOKEN, token, String); }

function factsOf_(row) {
  return [0, 1, 2, 3, 4].map(function (k) { return String(row[COL_.FACTS + k] || ''); });
}

// Який із ключів, надісланих пристроєм (d.key і d.keys — усі ключі з браузера), дає право на цей рядок.
// Дійсні: ключ із «Пари» та ключ, з яким людина підтверджувала участь («Участь»). Другий потрібен, щоб
// очищення ключа в «Парах» не закривало вхід пристрою, що реєструвався; а перейменування учасника
// (ключ у браузері зберігається під старим ім'ям) — не ламало вхід. Повертає '' якщо жоден не підходить.
function deviceKey_(row, d) {
  var given = [d.key].concat(d.keys || []).map(function (k) { return String(k || ''); });
  var key = String(row[COL_.KEY] || '');
  var jf = findJoin_(row[COL_.GIVER]);
  var regKey = jf ? String(jf.row[2] || '') : '';
  if (key && given.indexOf(key) !== -1) return key;
  if (regKey && given.indexOf(regKey) !== -1) return regKey;
  return '';
}

// Санта входить під своїм ПІБ → дізнається, кому дарує (повторний вхід показує того ж).
function login_(d) {
  var f = findByGiver_(d.name);
  if (!f) return { status: 'error', message: 'Вас немає серед учасників гри. Зверніться до адміністратора.' };
  var row = f.rows[f.idx];
  // Пускаємо лише пристрій, з якого підтверджено участь.
  // Звільнити ім'я (інший телефон): очистити клітинку «Ключ пристрою» в аркуші «Пари».
  var key = deviceKey_(row, d);
  if (!key) {
    if (row[COL_.KEY]) return { status: 'error', code: 'claimed', message: 'Увійти під цим ім\'ям можна лише з пристрою, з якого підтверджено участь. Якщо це ви — зверніться до адміністратора.' };
    key = newToken_() + newToken_();
  }
  if (String(row[COL_.KEY] || '') !== key && !row[COL_.KEY]) {
    f.sh.getRange(f.idx + 1, COL_.KEY + 1).setValue(key);
    f.sh.getRange(f.idx + 1, COL_.LOGINAT + 1).setValue(new Date());
  }
  return {
    status: 'ok',
    key: key,
    giver: row[COL_.GIVER],
    recipient: row[COL_.RECIPIENT],
    token: row[COL_.TOKEN],
    number: row[COL_.NUM],
    facts: factsOf_(row),
    locked: Number(row[COL_.ATTEMPTS]) > 0,
    state: String(row[COL_.STATUS])
  };
}

function saveFacts_(d) {
  var f = findByGiver_(d.name);
  if (!f) return { status: 'error', message: 'Учасника не знайдено' };
  var row = f.rows[f.idx];
  if (!deviceKey_(row, d)) return { status: 'error', message: 'Немає доступу: це ім\'я закріплене за іншим пристроєм.' };
  if (Number(row[COL_.ATTEMPTS]) > 0) return { status: 'error', message: 'Одержувач уже почав відгадувати — змінити факти не можна.' };
  var facts = (d.facts || []).map(function (s) { return String(s || '').replace(/\s+/g, ' ').trim(); });
  if (facts.length !== 5 || facts.some(function (s) { return !s; })) return { status: 'error', message: 'Потрібно заповнити всі 5 фактів' };
  if (facts.some(function (s) { return s.length > FACT_MAX_LEN_; })) return { status: 'error', message: 'Факт занадто довгий (максимум ' + FACT_MAX_LEN_ + ' символів)' };
  var r = f.idx + 1;
  f.sh.getRange(r, COL_.FACTS + 1, 1, 5).setValues([facts]);
  f.sh.getRange(r, COL_.STATUS + 1).setValue('грає');
  f.sh.getRange(r, COL_.UPDATED + 1).setValue(new Date());
  return { status: 'ok', token: row[COL_.TOKEN], number: row[COL_.NUM] };
}

// Одержувач сканує QR (токен) → бачить 3 факти + відкриті підказки.
function open_(d) {
  var f = findByToken_(d.token);
  if (!f) return { status: 'error', message: 'Цей QR-код не розпізнано.' };
  return view_(f.rows[f.idx]);
}

function view_(row) {
  var facts = factsOf_(row);
  var attempts = Number(row[COL_.ATTEMPTS]) || 0;
  var status = String(row[COL_.STATUS]);
  if (!facts[0]) return { status: 'ok', state: 'empty' };
  var shown = facts.slice(0, 3);
  if (attempts >= 1) shown.push(facts[3]);
  if (attempts >= 2) shown.push(facts[4]);
  var guesses = String(row[COL_.GUESSES] || '').split(' | ').filter(String);
  var res = { status: 'ok', state: status === 'вгадано' ? 'won' : (status === 'не вгадано' ? 'lost' : 'play'), facts: shown, attempts: attempts, max: MAX_ATTEMPTS_, guesses: guesses };
  if (res.state === 'won') res.giver = row[COL_.GIVER];
  return res;
}

function guess_(d) {
  var f = findByToken_(d.token);
  if (!f) return { status: 'error', message: 'Цей QR-код не розпізнано.' };
  var row = f.rows[f.idx];
  var attempts = Number(row[COL_.ATTEMPTS]) || 0;
  var status = String(row[COL_.STATUS]);
  if (!row[COL_.FACTS]) return { status: 'error', message: 'Санта ще не написав факти.' };
  if (status === 'вгадано' || status === 'не вгадано' || attempts >= MAX_ATTEMPTS_) return view_(row);
  var name = String(d.name || '').trim();
  if (!name) return { status: 'error', message: 'Оберіть ім\'я' };
  var guesses = String(row[COL_.GUESSES] || '').split(' | ').filter(String);
  if (guesses.some(function (g) { return norm_(g) === norm_(name); })) return { status: 'error', message: 'Цю людину ви вже називали.' };

  attempts++;
  guesses.push(name);
  var correct = norm_(name) === norm_(row[COL_.GIVER]);
  var newStatus = correct ? 'вгадано' : (attempts >= MAX_ATTEMPTS_ ? 'не вгадано' : 'грає');
  var r = f.idx + 1;
  f.sh.getRange(r, COL_.ATTEMPTS + 1).setValue(attempts);
  f.sh.getRange(r, COL_.STATUS + 1).setValue(newStatus);
  f.sh.getRange(r, COL_.GUESSES + 1).setValue(guesses.join(' | '));
  f.sh.getRange(r, COL_.UPDATED + 1).setValue(new Date());
  row[COL_.ATTEMPTS] = attempts; row[COL_.STATUS] = newStatus; row[COL_.GUESSES] = guesses.join(' | ');
  var v = view_(row);
  v.correct = correct;
  return v;
}

// ---------- сторінка адміністратора (?admin=1) ----------

// Потрібен ключ ADMIN_KEY (Apps Script → Project Settings → Script properties).
// Без ключа в налаштуваннях доступ вимкнено.
function isAdmin_(d) {
  var key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!key && String(d.key || '') === key;
}

// Реєстрація: хто підтвердив і хто ні. Гра: етикетки (номер, кому дарує, токен QR).
function admin_(d) {
  if (!isAdmin_(d)) return { status: 'error', message: 'Невірний ключ' };
  var pairs = sheet_(SHEET_PAIRS_);
  if (!pairs) {
    var yes = sortNames_(confirmed_().map(function (p) { return p.name; }));
    var no = listNames_().filter(function (n) { return yes.indexOf(n) === -1; });
    return { status: 'ok', phase: 'join', confirmed: yes, pending: no };
  }
  var items = pairs.getDataRange().getValues().slice(1).map(function (r) {
    return { num: Number(r[COL_.NUM]), giver: r[COL_.GIVER], recipient: r[COL_.RECIPIENT], token: r[COL_.TOKEN], hasFacts: !!r[COL_.FACTS], state: String(r[COL_.STATUS]) };
  }).sort(function (a, b) { return a.num - b.num; });
  return { status: 'ok', phase: 'game', items: items };
}

function adminStart_(d) {
  if (!isAdmin_(d)) return { status: 'error', message: 'Невірний ключ' };
  var res = start_();
  return res.status === 'ok' ? admin_(d) : res;
}

// ---------- для адміністратора (▶ Run у редакторі) ----------

function deleteSheet_(name) {
  var sh = sheet_(name);
  if (sh) SpreadsheetApp.getActiveSpreadsheet().deleteSheet(sh);
}

// Оновити аркуш «Реєстрація» (список учасників і хто підтвердив). Потрібно запустити один раз,
// щоб аркуш з'явився, далі він оновлюється сам. Також після ручних правок «Учасників» чи «Участі».
function refreshRegistrationSheet() {
  refreshStatusSheet_();
}

// Закрити реєстрацію й розподілити пари (те саме, що кнопка на ?admin=1).
function startGame() {
  var res = start_();
  if (res.status !== 'ok') throw new Error(res.message);
}

// Повернутись до реєстрації: видаляє пари разом із фактами, підтвердження участі лишаються.
function reopenRegistration() {
  deleteSheet_(SHEET_PAIRS_);
}

// Почати все спочатку: видаляє і пари, і підтвердження участі. «Учасники» не чіпає.
function resetGame() {
  deleteSheet_(SHEET_PAIRS_);
  deleteSheet_(SHEET_JOIN_);
  refreshStatusSafe_();
}
