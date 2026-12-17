const OE_TABLES = ['Exams', 'Results', 'Students', 'PDFs', 'Courses', 'Questions', 'Books'];
const OE_DEFAULT_SITE = {
  name: '', role: 'Teacher', org: '', about: '', contact: '', phone: '', email: '',
  education: '', photo: '', notices: []
};

function doGet(e) {
  if (e && e.parameter && e.parameter.health === '1') {
    return json_({ ok: true, r: { service: 'ONLINE_EXAM', status: 'ready' } });
  }
  return HtmlService.createTemplateFromFile('index').evaluate().setTitle('Online Exam');
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!body || typeof body.fn !== 'string' || !Array.isArray(body.args)) {
      throw new Error('Invalid request.');
    }
    const fn = OE_ACTIONS[body.fn];
    if (!fn) throw new Error('Unknown action: ' + body.fn);
    return json_({ ok: true, r: fn.apply(null, body.args) });
  } catch (err) {
    return json_({ ok: false, e: String(err && err.message || err) });
  }
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function setup() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('OE_SPREADSHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : null;
  if (!ss) {
    ss = SpreadsheetApp.create('ONLINE EXAM data');
    props.setProperty('OE_SPREADSHEET_ID', ss.getId());
  }
  OE_TABLES.forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (!sh.getLastRow()) sh.appendRow(['id', 'json']);
  });
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && OE_TABLES.indexOf('Sheet1') < 0) {
    ss.deleteSheet(first);
  }
  if (!props.getProperty('OE_SITE')) props.setProperty('OE_SITE', JSON.stringify(OE_DEFAULT_SITE));
  if (!props.getProperty('OE_FLAGS')) props.setProperty('OE_FLAGS', JSON.stringify({}));
  let initialPassword = null;
  if (!props.getProperty('OE_PASSWORD')) {
    initialPassword = Utilities.getUuid() + Utilities.getUuid();
    const salt = id_();
    props.setProperty('OE_PASSWORD', salt + ':' + hash_(initialPassword, salt));
  }
  return { spreadsheetId: ss.getId(), url: ss.getUrl(), initialPassword: initialPassword };
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('OE_SPREADSHEET_ID');
  if (!id) throw new Error('Run setup() from the Apps Script editor before deploying.');
  return SpreadsheetApp.openById(id);
}

function withLock_(work) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return work(); } finally { lock.releaseLock(); }
}

function rows_(table) {
  const sh = db_().getSheetByName(table);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter(function (row) { return row[0] !== ''; })
    .map(function (row) {
      try { return JSON.parse(row[1]); } catch (_) { return null; }
    }).filter(Boolean);
}

function row_(table, id) {
  return rows_(table).find(function (x) { return String(x.id) === String(id); }) || null;
}

function put_(table, value) {
  return withLock_(function () {
    const sh = db_().getSheetByName(table);
    const all = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    const index = all.findIndex(function (r) { return String(r[0]) === String(value.id); });
    const data = [String(value.id), JSON.stringify(value)];
    if (index < 0) sh.appendRow(data);
    else sh.getRange(index + 2, 1, 1, 2).setValues([data]);
    return value;
  });
}

function remove_(table, predicate) {
  return withLock_(function () {
    const sh = db_().getSheetByName(table);
    if (sh.getLastRow() < 2) return 0;
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    const keep = data.filter(function (r) {
      try { return !predicate(JSON.parse(r[1])); } catch (_) { return false; }
    });
    const removed = data.length - keep.length;
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, 2).setValues(keep);
    return removed;
  });
}

function props_() { return PropertiesService.getScriptProperties(); }
function config_(key, fallback) {
  const value = props_().getProperty(key);
  if (!value) return fallback;
  try { return JSON.parse(value); } catch (_) { return fallback; }
}
function setConfig_(key, value) { props_().setProperty(key, JSON.stringify(value)); }
function site_() { return Object.assign({}, OE_DEFAULT_SITE, config_('OE_SITE', {})); }
function flags_() { return config_('OE_FLAGS', {}); }
function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function hash_(value, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(value)
  ));
}
function auth_(password) {
  const stored = props_().getProperty('OE_PASSWORD');
  if (!stored) throw new Error('Teacher password has not been set.');
  const parts = stored.split(':');
  if (parts.length !== 2 || hash_(password, parts[0]) !== parts[1]) {
    throw new Error('Wrong password.');
  }
  return true;
}
function setPassword_(password) {
  if (!props_().getProperty('OE_SPREADSHEET_ID')) throw new Error('Run setup() from the Apps Script editor first.');
  if (props_().getProperty('OE_PASSWORD')) throw new Error('Password is already set.');
  if (String(password || '').length < 4) throw new Error('Use at least 4 characters.');
  const salt = id_();
  props_().setProperty('OE_PASSWORD', salt + ':' + hash_(password, salt));
  return true;
}
function total_(exam) {
  return (exam.questions || []).reduce(function (sum, q) {
    return sum + (Number(q.marks) || 1);
  }, 0);
}
function isWritten_(q) { return q.type === 'written' || q.type === 'essay'; }
function cleanStudent_(student) {
  const copy = Object.assign({}, student);
  delete copy.pin;
  delete copy.pinHash;
  delete copy.pinSalt;
  return copy;
}
function verifyPin_(student, pin) {
  if (student.pinHash && student.pinSalt) return hash_(pin, student.pinSalt) === student.pinHash;
  return student.pin === pin;
}
function validToken_(student, token) {
  const prefix = 'tk_' + student.roll;
  return typeof token === 'string' && token.indexOf(prefix) === 0 &&
    verifyPin_(student, token.slice(prefix.length));
}
function findStudent_(roll) {
  const key = String(roll || '').trim().toLowerCase();
  return rows_('Students').find(function (s) {
    return String(s.roll).trim().toLowerCase() === key;
  }) || null;
}
function checkStudent_(roll, token) {
  roll = String(roll || '').trim();
  if (!roll) throw new Error('Roll is required.');
  if ((config_('OE_BLOCKED', []) || []).indexOf(roll.toLowerCase()) >= 0) {
    throw new Error('Your teacher has blocked this roll. Please contact your teacher.');
  }
  const student = findStudent_(roll);
  const valid = student && validToken_(student, token);
  if (!valid && config_('OE_REQUIRE_PROFILE', false)) {
    throw new Error('Only registered students can take exams. Make your profile or log in first.');
  }
  const status = valid && flags_().approval ? (student.status || 'pending') : (flags_().approval ? 'pending' : 'ok');
  return { ok: true, name: valid ? student.name : '', status: status };
}
function requireApproved_(roll, token) {
  const access = checkStudent_(roll, token);
  if (flags_().approval && access.status !== 'ok') {
    throw new Error('শিক্ষকের অনুমোদন না পাওয়া পর্যন্ত এই ফিচার ব্যবহার করা যাবে না।');
  }
  return access;
}
function studentAccess_(roll, token) {
  if (flags_().approval || config_('OE_REQUIRE_PROFILE', false)) return requireApproved_(roll, token);
  return roll ? checkStudent_(roll, token) : { ok: true, status: 'ok' };
}
function aiKey_() { return props_().getProperty('OE_GEMINI_KEY') || ''; }
function chargeAi_(roll, units, perStudent) {
  units = Math.max(1, Math.min(600, Math.floor(Number(units) || 1)));
  return withLock_(function () {
    const nowWindow = Math.floor(Date.now() / (6 * 60 * 60 * 1000));
    const p = props_(), last = Number(p.getProperty('OE_AI_WINDOW'));
    if (last !== nowWindow) {
      p.getKeys().filter(function (key) { return key.indexOf('OE_AI_USER_') === 0; })
        .forEach(function (key) { p.deleteProperty(key); });
      p.setProperty('OE_AI_WINDOW', String(nowWindow));
      p.setProperty('OE_AI_GLOBAL', JSON.stringify({ window: nowWindow, count: 0 }));
    }
    const global = config_('OE_AI_GLOBAL', { window: nowWindow, count: 0 });
    const nextGlobal = (global.window === nowWindow ? global.count : 0) + units;
    if (nextGlobal > 600) throw new Error('AI quota reached for this site. Please try again later.');
    let userKey = '';
    if (perStudent) {
      userKey = 'OE_AI_USER_' + hash_(String(roll || 'guest').toLowerCase(), 'oe-ai-quota').replace(/[+/=]/g, '');
      const current = config_(userKey, { window: nowWindow, count: 0 });
      if ((current.window === nowWindow ? current.count : 0) + units > 40) {
        throw new Error('Your AI limit is 40 requests/questions per 6 hours. Please try again later.');
      }
      setConfig_(userKey, { window: nowWindow, count: (current.window === nowWindow ? current.count : 0) + units });
    }
    setConfig_('OE_AI_GLOBAL', { window: nowWindow, count: nextGlobal });
  });
}
function gemini_(prompt, jsonMode) {
  return geminiParts_([{ text: prompt }], jsonMode);
}
function geminiParts_(parts, jsonMode) {
  const key = aiKey_();
  if (!key) throw new Error('AI is not set up yet. Ask your teacher.');
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + encodeURIComponent(key);
  const generationConfig = { temperature: 0.4 };
  if (jsonMode) generationConfig.responseMimeType = 'application/json';
  const response = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: parts }], generationConfig: generationConfig })
  });
  const status = response.getResponseCode();
  const body = JSON.parse(response.getContentText() || '{}');
  if (status < 200 || status >= 300) {
    throw new Error((body.error && body.error.message) || 'Gemini request failed (' + status + ').');
  }
  const text = (((body.candidates || [])[0] || {}).content || {}).parts || [];
  const output = text.map(function (p) { return p.text || ''; }).join('').trim();
  if (!output) throw new Error('AI returned an empty response.');
  if (!jsonMode) return output;
  try { return JSON.parse(output.replace(/^```(?:json)?\s*|\s*```$/g, '')); }
  catch (_) { throw new Error('AI returned invalid JSON. Please retry.'); }
}
function aiQuestions_(topic, count, pdfData, studentRoll, isStudent) {
  const n = Math.max(1, Math.min(30, Number(count) || 10));
  chargeAi_(studentRoll, n, !!isStudent);
  const prompt = 'Create ' + n + ' accurate multiple-choice questions about: ' + topic +
    '. Return JSON array only. Each item must have q, opts (four strings), correct (0-3), exp, type:"mcq", marks:1. Use Bengali where suitable.';
  const result = geminiParts_(pdfData ? [
    { text: prompt }, { inlineData: { mimeType: 'application/pdf', data: pdfData } }
  ] : [{ text: prompt }], true);
  if (!Array.isArray(result)) throw new Error('AI response must be a question array.');
  return result.filter(function (q) {
    return q && q.q && Array.isArray(q.opts) && q.opts.length >= 2 &&
      Number(q.correct) >= 0 && Number(q.correct) < q.opts.length;
  }).slice(0, n);
}
function driveFile_(name, base64, mime) {
  if (!base64) throw new Error('No file data received.');
  const bytes = Utilities.base64Decode(String(base64).replace(/^data:[^,]+,/, ''));
  if (bytes.length > 10 * 1024 * 1024) throw new Error('File is larger than 10 MB.');
  const blob = Utilities.newBlob(bytes, mime || 'application/pdf', name || 'upload.pdf');
  const file = DriveApp.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: file.getId(), size: file.getSize(), name: file.getName() };
}
function pdfList_() {
  return rows_('PDFs').map(function (p) {
    return { id: p.id, title: p.title, section: p.section, subj: p.subj, fileId: p.fileId,
      size: p.size || 0, created: p.created, qcount: (p.qs || []).length, chapter: p.chapter || '' };
  });
}
function stripExam_(x) {
  return { id: x.id, title: x.title, subject: x.subject, minutes: x.minutes,
    count: (x.questions || []).length, marks: total_(x), neg: x.neg || 0,
    section: x.section || '', subj: x.subj || '', lock: x.lock !== false, chapter: x.chapter || '' };
}
function resultReview_(exam, result) {
  return (exam.questions || []).map(function (q, i) {
    return { q: q.q, opts: q.opts || [], type: q.type || 'mcq', marks: Number(q.marks) || 1,
      correct: isWritten_(q) ? null : q.correct,
      chosen: result.answers[i] == null ? (isWritten_(q) ? '' : -1) : result.answers[i],
      exp: q.exp || '', got: result.manual && result.manual[i] != null ? result.manual[i] : null };
  });
}

const OE_ACTIONS = {
  boot: function () { return { site: getSite(), exams: listOpenExams() }; },
  ping: function () { return true; },
  hasPassword: function () { return !!props_().getProperty('OE_PASSWORD'); },
  setPassword: setPassword_,
  teacherLogin: function (pw) { auth_(pw); return true; },
  changePassword: function (pw, next) {
    auth_(pw);
    if (String(next || '').length < 6) throw new Error('New password must be at least 6 characters.');
    const salt = id_();
    props_().setProperty('OE_PASSWORD', salt + ':' + hash_(next, salt));
    return true;
  },
  getSite: getSite,
  saveSite: function (pw, site) {
    auth_(pw);
    const old = site_();
    const next = Object.assign({}, old, site || {}, { photo: old.photo || '' });
    setConfig_('OE_SITE', next);
    return next;
  },
  savePhoto: function (pw, url) {
    auth_(pw);
    const site = site_(); site.photo = url || ''; setConfig_('OE_SITE', site); return site.photo;
  },
  fastSiteFile: function (pw) {
    auth_(pw);
    const html = HtmlService.createHtmlOutputFromFile('index').getContent();
    const file = DriveApp.createFile('index.html', html, MimeType.HTML);
    return { url: file.getUrl() };
  },
  saveNotices: function (pw, list) {
    auth_(pw);
    const site = site_(); site.notices = Array.isArray(list) ? list.slice(0, 50) : [];
    setConfig_('OE_SITE', site); return site.notices;
  },
  listOpenExams: function () {
    return rows_('Exams').filter(function (x) { return x.open; }).map(stripExam_);
  },
  getExam: function (id) {
    const x = row_('Exams', id);
    if (!x || !x.open) throw new Error('This exam is closed or not found.');
    return { id: x.id, title: x.title, subject: x.subject, minutes: x.minutes, shuffle: !!x.shuffle,
      neg: x.neg || 0, lock: x.lock !== false, section: x.section || '', subj: x.subj || '',
      questions: (x.questions || []).map(function (q) {
        return { q: q.q, opts: q.opts || [], type: q.type || 'mcq', marks: Number(q.marks) || 1 };
      }) };
  },
  saveExam: function (pw, ex) {
    auth_(pw);
    if (!ex || !String(ex.title || '').trim()) throw new Error('Exam title is required.');
    const questions = (ex.questions || []).filter(function (q) {
      return q && q.q && (isWritten_(q) || (q.opts || []).length >= 2);
    });
    if (!questions.length) throw new Error('Add at least one valid question.');
    let x = ex.id ? row_('Exams', ex.id) : null;
    x = Object.assign(x || { id: id_(), created: Date.now() }, ex, {
      title: String(ex.title).trim(), questions: questions,
      minutes: Math.max(0, Number(ex.minutes) || 0), neg: Math.max(0, Number(ex.neg) || 0),
      open: !!ex.open, showResult: ex.showResult !== false, shuffle: !!ex.shuffle,
      lock: ex.lock !== false, section: ex.section || '', subj: ex.subj || ''
    });
    put_('Exams', x); return x.id;
  },
  setExamOpen: function (pw, id, open) {
    auth_(pw); const x = row_('Exams', id);
    if (!x) throw new Error('Exam not found.');
    x.open = !!open; put_('Exams', x); return true;
  },
  deleteExam: function (pw, id) {
    auth_(pw); remove_('Exams', function (x) { return x.id === id; }); return true;
  },
  submitExam: function (id, name, roll, answers, away, token) {
    name = String(name || '').trim(); roll = String(roll || '').trim();
    if (!name || !roll) throw new Error('Name and roll are required.');
    requireApproved_(roll, token);
    const exam = row_('Exams', id);
    if (!exam || !exam.open) throw new Error('This exam is closed now.');
    if (rows_('Results').some(function (r) { return r.examId === id && r.roll.toLowerCase() === roll.toLowerCase(); })) {
      throw new Error('This roll has already submitted this exam.');
    }
    answers = Array.isArray(answers) ? answers : [];
    let auto = 0, pending = false;
    const normalized = exam.questions.map(function (q, i) {
      const answer = answers[i];
      if (isWritten_(q)) { pending = true; return String(answer || '').trim(); }
      const choice = answer == null ? -1 : Number(answer);
      if (choice === Number(q.correct)) auto += Number(q.marks) || 1;
      else if (choice >= 0) auto -= Number(exam.neg) || 0;
      return choice;
    });
    auto = Math.round(auto * 100) / 100;
    const total = total_(exam);
    const result = { id: id_(), time: Date.now(), examId: id, name: name, roll: roll,
      auto: auto, score: auto, total: total, percent: total ? Math.round(auto * 1000 / total) / 10 : 0,
      answers: normalized, manual: {}, checked: !pending, away: Number(away) || 0 };
    put_('Results', result);
    if (!exam.showResult) return { submitted: true, pending: pending };
    return { submitted: true, score: result.score, total: total, percent: result.percent,
      pending: pending, neg: exam.neg || 0, review: resultReview_(exam, result) };
  },
  getMyResults: function (roll, token) {
    roll = String(roll || '').trim();
    if (!roll) throw new Error('Write your roll first.');
    const student = findStudent_(roll);
    if (student && !validToken_(student, token)) {
      throw new Error('এই রোলের প্রোফাইল আছে। নিজের রেজাল্ট দেখতে রোল + PIN দিয়ে লগইন করো।');
    }
    const exams = rows_('Exams');
    const results = rows_('Results').filter(function (r) {
      const x = exams.find(function (e) { return e.id === r.examId; });
      return r.roll.toLowerCase() === roll.toLowerCase() && x && x.showResult;
    }).map(function (r) {
      const x = exams.find(function (e) { return e.id === r.examId; });
      const same = rows_('Results').filter(function (o) { return o.examId === r.examId && o.checked; });
      return { id: r.id, note: r.note || '', examTitle: x.title, name: r.name, score: r.score,
        total: r.total, percent: r.percent, checked: r.checked, time: r.time, section: x.section || '',
        subj: x.subj || '', rank: r.checked ? 1 + same.filter(function (o) { return o.score > r.score; }).length : 0,
        of: same.length };
    });
    return results.reverse();
  },
  getMyReview: function (id, roll, token) {
    const r = rows_('Results').find(function (x) { return x.id === id && x.roll.toLowerCase() === String(roll).toLowerCase(); });
    if (!r) throw new Error('Result not found.');
    const student = findStudent_(roll);
    if (student && !validToken_(student, token)) throw new Error('Log in to view your result.');
    const x = row_('Exams', r.examId);
    if (!x || !x.showResult) throw new Error('Your teacher has not shared the answers of this exam.');
    return { title: x.title, examId: x.id, neg: x.neg || 0, note: r.note || '', name: r.name,
      score: r.checked ? r.score : r.auto, total: r.total, percent: r.percent, pending: !r.checked,
      review: resultReview_(x, r) };
  },
  checkStudent: checkStudent_,
  saveProfile: function (p) {
    p = p || {};
    const roll = String(p.roll || '').trim();
    if (!p.name || !roll) throw new Error('Name and roll are required.');
    if (String(p.pin || '').length < 4) throw new Error('PIN must be at least 4 digits/letters.');
    const old = findStudent_(roll);
    if (old && !verifyPin_(old, p.oldPin || p.pin)) {
      throw new Error('This roll already has a profile. Log in with the correct PIN.');
    }
    const salt = id_();
    const student = Object.assign(old || { id: roll.toLowerCase(), created: Date.now() }, {
      roll: roll, name: String(p.name).trim(), cls: p.cls || '', school: p.school || '',
      phone: p.phone || '', gname: p.gname || '', gphone: p.gphone || '', gemail: p.gemail || '',
      pinSalt: salt, pinHash: hash_(p.pin, salt),
      status: old ? (old.status || 'ok') : (flags_().approval ? 'pending' : 'ok')
    });
    put_('Students', student);
    return Object.assign(cleanStudent_(student), { token: 'tk_' + roll + p.pin });
  },
  loadProfile: function (roll, pin) {
    const s = findStudent_(roll);
    if (!s || !verifyPin_(s, pin)) throw new Error('Roll or PIN is wrong.');
    if ((config_('OE_BLOCKED', []) || []).indexOf(s.roll.toLowerCase()) >= 0) throw new Error('Your teacher has blocked this roll.');
    return Object.assign(cleanStudent_(s), { token: 'tk_' + s.roll + pin });
  },
  deleteStudent: function (pw, roll) {
    auth_(pw); remove_('Students', function (s) { return s.roll === roll; }); return true;
  },
  approveStudents: function (pw, rolls, yes) {
    auth_(pw); const set = (rolls || []).map(function (r) { return String(r).toLowerCase(); });
    rows_('Students').forEach(function (s) {
      if (set.indexOf(s.roll.toLowerCase()) >= 0) { s.status = yes ? 'ok' : 'rejected'; put_('Students', s); }
    });
    return set.length;
  },
  setBlocked: function (pw, roll, on) {
    auth_(pw); const key = String(roll).trim().toLowerCase();
    const all = config_('OE_BLOCKED', []).filter(function (x) { return x !== key; });
    if (on) all.push(key); setConfig_('OE_BLOCKED', all); return all;
  },
  setAccess: function (pw, o) {
    auth_(pw); o = o || {};
    if ('requireProfile' in o) setConfig_('OE_REQUIRE_PROFILE', !!o.requireProfile);
    if ('aiOn' in o) setConfig_('OE_AI_ON', !!o.aiOn);
    const f = flags_();
    ['approval', 'qbOn', 'pdfOn', 'autoExp', 'stuGen', 'aiChat', 'profiles', 'sections',
      'autoGuard', 'courseOn', 'engOn', 'studyOn', 'guardOn', 'homeChat'].forEach(function (k) {
      if (k in o) f[k] = o[k];
    });
    setConfig_('OE_FLAGS', f); return true;
  },
  teacherData: function (pw) {
    auth_(pw);
    const safeStudents = rows_('Students').map(cleanStudent_);
    return { exams: rows_('Exams'), results: rows_('Results'), students: safeStudents, pdfs: pdfList_(),
      courses: rows_('Courses').reverse(), flags: flags_(), blocked: config_('OE_BLOCKED', []),
      requireProfile: config_('OE_REQUIRE_PROFILE', false), aiOn: config_('OE_AI_ON', true),
      aiKey: !!aiKey_(), sheetUrl: db_().getUrl(), appUrl: ScriptApp.getService().getUrl() || '' };
  },
  setMarks: function (pw, id, manual) {
    auth_(pw); const r = row_('Results', id);
    if (!r) throw new Error('Result not found.');
    const x = row_('Exams', r.examId);
    if (!x) throw new Error('This exam was deleted.');
    let extra = 0; const checked = {};
    x.questions.forEach(function (q, i) {
      if (!isWritten_(q)) return;
      let mark = Number(manual && manual[i]); if (!isFinite(mark)) mark = 0;
      mark = Math.max(0, Math.min(Number(q.marks) || 1, mark));
      checked[i] = mark; extra += mark;
    });
    r.manual = checked; r.score = Math.round((r.auto + extra) * 100) / 100;
    r.percent = r.total ? Math.round(r.score * 1000 / r.total) / 10 : 0; r.checked = true;
    put_('Results', r); return { score: r.score, percent: r.percent };
  },
  setNote: function (pw, id, text) {
    auth_(pw); const r = row_('Results', id); if (!r) throw new Error('Result not found.');
    r.note = String(text || '').slice(0, 2000); put_('Results', r); return true;
  },
  deleteResult: function (pw, examId, roll) {
    auth_(pw); remove_('Results', function (r) { return r.examId === examId && r.roll === roll; }); return true;
  },
  getMerit: function (id, roll) {
    const x = row_('Exams', id);
    if (!x || !x.showResult) return { top: [], rank: 0, of: 0 };
    const list = rows_('Results').filter(function (r) { return r.examId === id && r.checked; })
      .sort(function (a, b) { return b.score - a.score || a.time - b.time; });
    const mine = list.find(function (r) { return r.roll.toLowerCase() === String(roll || '').toLowerCase(); });
    return { top: list.slice(0, 10).map(function (r) {
      return { name: r.name, score: r.score, total: r.total, percent: r.percent,
        me: !!roll && r.roll.toLowerCase() === String(roll).toLowerCase() };
    }), rank: mine ? 1 + list.filter(function (r) { return r.score > mine.score; }).length : 0, of: list.length };
  },
  sendGuardian: function (pw, resultId) {
    auth_(pw); const r = row_('Results', resultId);
    if (!r) throw new Error('Result not found.');
    const s = findStudent_(r.roll);
    if (!s || !s.gemail) throw new Error('This student has no guardian email.');
    MailApp.sendEmail(s.gemail, 'Exam result: ' + r.name, r.name + ' scored ' + r.score + '/' + r.total + ' (' + r.percent + '%).');
    return s.gemail;
  },
  sendMarkSheets: function (pw, rolls) {
    auth_(pw); const out = { sent: [], noEmail: [], noResult: [], failed: [], quota: MailApp.getRemainingDailyQuota() };
    (rolls || []).forEach(function (roll) {
      const s = findStudent_(roll);
      const results = rows_('Results').filter(function (r) { return r.roll.toLowerCase() === String(roll).toLowerCase(); });
      if (!results.length) { out.noResult.push({ roll: roll }); return; }
      if (!s || !s.gemail) { out.noEmail.push({ roll: roll }); return; }
      try {
        const body = results.map(function (r) { return r.name + ': ' + r.score + '/' + r.total + ' (' + r.percent + '%)'; }).join('\n');
        MailApp.sendEmail(s.gemail, 'Exam results', body);
        out.sent.push({ roll: roll, name: s.name, to: s.gemail });
      } catch (e) { out.failed.push({ roll: roll, why: String(e.message || e) }); }
    });
    return out;
  },
  listPdfs: pdfList_,
  getPdfQuestions: function (id) {
    const p = row_('PDFs', id);
    if (!p) throw new Error('PDF not found.');
    if (!(p.qs || []).length) throw new Error('No questions have been generated for this PDF yet.');
    return { pdf: p, questions: p.qs };
  },
  uploadPdf: function (pw, m) {
    auth_(pw); m = m || {};
    const file = driveFile_(m.name || m.title || 'document.pdf', m.data, 'application/pdf');
    const p = { id: id_(), title: m.title || m.name || file.name, section: m.section || '',
      subj: m.subj || '', chapter: m.chapter || '', fileId: file.id, size: file.size,
      created: Date.now(), qs: [] };
    put_('PDFs', p); return p.id;
  },
  addPdfLink: function (pw, m) {
    auth_(pw); m = m || {};
    const match = String(m.link || '').match(/[-\w]{25,}/);
    if (!match) throw new Error('This is not a Google Drive link.');
    const file = DriveApp.getFileById(match[0]);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const p = { id: id_(), title: m.title || file.getName(), section: m.section || '',
      subj: m.subj || '', chapter: m.chapter || '', fileId: file.getId(), size: file.getSize(),
      created: Date.now(), qs: [] };
    put_('PDFs', p); return true;
  },
  setPdfMeta: function (pw, id, m) {
    auth_(pw); const p = row_('PDFs', id); if (!p) throw new Error('PDF not found.');
    ['title', 'section', 'subj', 'chapter'].forEach(function (k) { if (k in m) p[k] = m[k]; });
    put_('PDFs', p); return true;
  },
  deletePdf: function (pw, id) {
    auth_(pw); remove_('PDFs', function (p) { return p.id === id; }); return true;
  },
  setPdfQuestions: function (pw, id, qs) {
    auth_(pw); const p = row_('PDFs', id); if (!p) throw new Error('PDF not found.');
    p.qs = Array.isArray(qs) ? qs : []; put_('PDFs', p); return p.qs.length;
  },
  genPdfQuestions: function (pw, id, n, append) {
    auth_(pw); const p = row_('PDFs', id); if (!p) throw new Error('PDF not found.');
    const pdf = Utilities.base64Encode(DriveApp.getFileById(p.fileId).getBlob().getBytes());
    const fresh = aiQuestions_('Generate questions from the PDF titled "' + p.title + '".', n, pdf);
    p.qs = (append ? p.qs || [] : []).concat(fresh); put_('PDFs', p);
    return { added: fresh.length, total: p.qs.length, questions: p.qs, fresh: fresh };
  },
  genPdfForStudent: function (id, roll, token, more, focus) {
    const p = row_('PDFs', id); if (!p) throw new Error('PDF not found.');
    if (!aiKey_()) throw new Error('AI is not set up yet. Ask your teacher.');
    studentAccess_(roll, token);
    const pdf = Utilities.base64Encode(DriveApp.getFileById(p.fileId).getBlob().getBytes());
    const qs = aiQuestions_('Generate questions from the PDF titled "' + p.title + '". Focus: ' + (focus || 'general'), 10, pdf, roll, true);
    p.qs = (more ? p.qs || [] : []).concat(qs); put_('PDFs', p);
    return { added: qs.length, total: p.qs.length, fresh: qs };
  },
  qbCounts: function () {
    const counts = {};
    rows_('Questions').forEach(function (q) { const k = q.section + '|' + q.subj; counts[k] = (counts[k] || 0) + 1; });
    rows_('PDFs').forEach(function (p) { if ((p.qs || []).length) { const k = p.section + '|' + p.subj; counts[k] = (counts[k] || 0) + p.qs.length; } });
    return counts;
  },
  qbList: function (section, subject) {
    if (flags_().qbOn === false) throw new Error('প্রশ্ন ব্যাংক এখন বন্ধ আছে।');
    const own = rows_('Questions').filter(function (q) {
      return (!section || q.section === section) && (!subject || q.subj === subject);
    });
    const seen = new Set(own.map(function (q) { return String(q.q).trim(); }));
    rows_('PDFs').filter(function (p) {
      return (!section || p.section === section) && (!subject || p.subj === subject);
    }).forEach(function (p) {
      (p.qs || []).forEach(function (q, i) {
        if (!seen.has(String(q.q).trim())) own.push({ id: 'p:' + p.id + ':' + i, section: p.section,
          subj: p.subj, ch: p.chapter || '', board: '', year: '', q: q.q, opts: q.opts,
          correct: q.correct, exp: q.exp || '', src: 'pdf', from: p.title });
      });
    });
    return own;
  },
  qbAdd: function (pw, meta, questions) {
    auth_(pw); meta = meta || {};
    const valid = (questions || []).filter(function (q) { return q && q.q && (q.opts || []).length >= 2; });
    if (!valid.length) throw new Error('No valid MCQ questions found.');
    valid.forEach(function (q) {
      put_('Questions', { id: id_(), section: meta.section || '', subj: meta.subj || '',
        ch: /^\d{1,2}$/.test(String(meta.chapter || '')) ? String(meta.chapter) : '',
        board: meta.board || '', year: meta.year || '', q: q.q, opts: q.opts,
        correct: Number(q.correct) || 0, exp: q.exp || '', src: meta.src || 'teacher' });
    });
    return valid.length;
  },
  qbDelete: function (pw, ids) {
    auth_(pw); const set = new Set(ids || []);
    return remove_('Questions', function (q) { return set.has(q.id); });
  },
  qbFromPdf: function (pw, id, meta) {
    auth_(pw); const p = row_('PDFs', id);
    if (!p || !(p.qs || []).length) throw new Error('এই PDF এ এখনো প্রশ্ন নেই।');
    meta = Object.assign({ section: p.section, subj: p.subj, src: 'pdf', chapter: p.chapter || '' }, meta || {});
    return OE_ACTIONS.qbAdd(pw, meta, p.qs);
  },
  aiMakeQuestions: function (pw, options) {
    auth_(pw); options = options || {}; return aiQuestions_(options.topic || 'general knowledge', options.n);
  },
  qbAI: function (pw, meta) {
    auth_(pw); meta = meta || {};
    const qs = aiQuestions_(meta.topic || ((meta.subjLabel || '') + ' ' + (meta.chapter || '')), meta.n);
    return OE_ACTIONS.qbAdd(pw, Object.assign({}, meta, { src: 'ai' }), qs);
  },
  autoExplain: function (id, indexes) {
    const x = row_('Exams', id); if (!x) throw new Error('Exam not found.');
    if (!x.showResult) throw new Error('Your teacher has not shared the answers of this exam.');
    indexes = (indexes || []).slice(0, 25);
    chargeAi_('', indexes.length, true);
    const out = {}; indexes.forEach(function (i) {
      const q = x.questions[i];
      if (q && !q.exp) q.exp = gemini_('Explain the correct answer briefly in Bengali: ' + q.q +
        '\nOptions: ' + JSON.stringify(q.opts) + '\nCorrect option index: ' + q.correct, false);
      if (q) out[i] = q.exp;
    });
    put_('Exams', x); return out;
  },
  setAIKey: function (pw, key) {
    auth_(pw); key = String(key || '').trim();
    if (key) props_().setProperty('OE_GEMINI_KEY', key);
    else props_().deleteProperty('OE_GEMINI_KEY');
    return !!key;
  },
  testAI: function (pw) { auth_(pw); return gemini_('Reply with a short greeting in Bengali.', false); },
  askAI: function (question, history, roll, token) {
    if (!aiKey_() || config_('OE_AI_ON', true) === false) throw new Error('AI is not set up yet. Ask your teacher.');
    studentAccess_(roll, token);
    chargeAi_(roll, 1, true);
    const previous = Array.isArray(history) ? history.slice(-12).map(function (m) {
      return String(m.role || 'user') + ': ' + String(m.text || '').slice(0, 1000);
    }).join('\n') : '';
    return gemini_('You are a helpful Bengali education tutor. Keep answers safe and age-appropriate.\n' +
      previous + '\nStudent question: ' + String(question || '').slice(0, 2000), false);
  },
  englishAI: function (kind, topic, level, roll, token) {
    studentAccess_(roll, token);
    chargeAi_(roll, kind === 'quiz' ? 6 : 1, true);
    const prompt = kind === 'quiz'
      ? 'Create 6 ' + level + ' English grammar MCQs about ' + topic + '. Return JSON array. Each object: q, opts (4), correct (0-3), exp, type:"mcq", marks:1.'
      : kind === 'check'
        ? 'Check this English writing. Return JSON object: score (0-10), praise, corrected, better, tips, mistakes array of {wrong,right,why}. Task and writing: ' + topic
        : kind === 'story'
          ? 'Write a short English learner story about "' + topic + '" at level ' + level + '. Return JSON: title,titleBn,moral,lines array of {en,bn},words array of {w,bn}.'
          : 'Translate the following English into Bengali. Return JSON: lines array of {en,pron,bn}, words array of {w,pron,bn}. Text: ' + String(topic || '').slice(0, 3000);
    return gemini_(prompt, true);
  },
  memoryAI: function (question, roll, token) {
    studentAccess_(roll, token);
    chargeAi_(roll, 1, true);
    return gemini_('Create a Bengali memory aid for: ' + question +
      '. Return JSON with title, points array, rhymes array of {lines array of {l,why},meaning}, codes array of {code,stands}, tricks array, story.', true);
  },
  studentPdfAI: function (data, name, focus, roll, token, mode, text) {
    studentAccess_(roll, token);
    chargeAi_(roll, 1, true);
    const prompt = 'Analyze this study PDF/text titled ' + name + '. Focus: ' + (focus || 'key ideas') +
      '. ' + (mode === 'qa' ? 'Return JSON {important:[{q,a,kind}]}.' :
        'Return JSON {title,summary,topics:[{t,why}],important:[{q,a,kind}],mcq:[{q,opts,correct,exp}]}.') +
      '\nExtracted text: ' + String(text || '').slice(0, 18000);
    return data ? geminiParts_([
      { text: prompt }, { inlineData: { mimeType: 'application/pdf', data: String(data).replace(/^data:[^,]+,/, '') } }
    ], true) : gemini_(prompt, true);
  },
  listCourses: function () {
    return rows_('Courses').filter(function (c) { return c.open; }).map(function (c) {
      const n = {}, subs = new Set();
      (c.items || []).forEach(function (it) { n[it.type] = (n[it.type] || 0) + 1; if (it.subj) subs.add(it.subj); });
      return { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc,
        free: !!c.free, count: (c.items || []).length, n: n, subs: Array.from(subs) };
    }).reverse();
  },
  getCourse: function (id, roll, token, code) {
    const c = row_('Courses', id);
    if (!c || !c.open) throw new Error('কোর্সটি পাওয়া যায়নি বা বন্ধ আছে।');
    const key = String(roll || '').toLowerCase();
    c.allowed = c.allowed || [];
    studentAccess_(roll, token);
    if (!c.free) {
      if (!key) throw new Error('LOCKED');
      if (c.allowed.indexOf(key) < 0) {
        if (String(code || '').trim().toUpperCase() !== String(c.code || '').toUpperCase()) throw new Error('LOCKED');
        c.allowed.push(key); put_('Courses', c);
      }
    }
    const items = (c.items || []).map(function (it) {
      const item = Object.assign({}, it);
      if (it.type === 'exam') {
        const x = row_('Exams', it.examId);
        item.title = item.title || (x ? x.title : 'Exam');
        item.ready = !!(x && x.open); item.count = x ? x.questions.length : 0; item.minutes = x ? x.minutes : 0;
      }
      if (it.type === 'pdf') {
        const p = row_('PDFs', it.pdfId);
        item.title = item.title || (p ? p.title : 'PDF');
        item.fileId = p ? p.fileId : ''; item.ready = !!p;
      }
      return item;
    });
    return { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc, items: items };
  },
  saveCourse: function (pw, course) {
    auth_(pw); if (!course || !String(course.title || '').trim()) throw new Error('কোর্সের নাম লিখুন।');
    const old = course.id ? row_('Courses', course.id) : null;
    const value = Object.assign(old || { id: id_(), created: Date.now() }, course, {
      title: String(course.title).trim(), open: !!course.open, free: !!course.free,
      code: String(course.code || '').toUpperCase() || id_().slice(0, 6).toUpperCase(),
      allowed: course.allowed || (old && old.allowed) || [], items: course.items || []
    });
    put_('Courses', value); return value.id;
  },
  deleteCourse: function (pw, id) { auth_(pw); remove_('Courses', function (c) { return c.id === id; }); return true; },
  gbList: function () {
    return rows_('Books').map(function (b) {
      const qs = rows_('Questions').filter(function (q) { return q.book === b.id; });
      return { id: b.id, title: b.title, section: b.section, subj: b.subj, count: qs.length,
        chapters: new Set(qs.map(function (q) { return q.subj + '|' + q.ch + '|' + q.chname; })).size,
        parts: (b.parts || []).map(function (p, i) { return { name: p.n, size: p.s, done: (b.done || {})[i] || 0 }; }),
        created: b.created };
    });
  },
  gbQs: function (id) {
    return rows_('Questions').filter(function (q) { return q.book === id; }).map(function (q) {
      return { q: q.q, opts: q.opts, correct: q.correct, exp: q.exp, ch: q.ch, chname: q.chname, subj: q.subj };
    });
  },
  gbSave: function (pw, meta) {
    auth_(pw); if (!meta || !String(meta.title || '').trim()) throw new Error('বইয়ের নাম লিখুন।');
    const b = meta.id ? row_('Books', meta.id) : null;
    const value = Object.assign(b || { id: id_(), parts: [], done: {}, created: Date.now() }, meta);
    put_('Books', value); return value.id;
  },
  gbAddFolder: function (pw, id, link) {
    auth_(pw); const b = row_('Books', id); if (!b) throw new Error('বই পাওয়া যায়নি।');
    const match = String(link || '').match(/[-\w]{20,}/); if (!match) throw new Error('এটা Google Drive ফোল্ডারের লিংক না।');
    const folder = DriveApp.getFolderById(match[0]), files = folder.getFilesByType(MimeType.PDF), skipped = [];
    b.parts = b.parts || [];
    while (files.hasNext()) {
      const f = files.next();
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      b.parts.push({ f: f.getId(), n: f.getName(), s: f.getSize() });
    }
    put_('Books', b); return { parts: b.parts.length, skipped: skipped };
  },
  gbAddPart: function (pw, id, meta) {
    auth_(pw); const b = row_('Books', id); if (!b) throw new Error('বই পাওয়া যায়নি।');
    const f = driveFile_(meta.name, meta.data, 'application/pdf');
    b.parts = b.parts || []; b.parts.push({ f: f.id, n: f.name, s: f.size }); put_('Books', b); return b.parts.length;
  },
  gbDelete: function (pw, id) {
    auth_(pw); remove_('Books', function (b) { return b.id === id; });
    remove_('Questions', function (q) { return q.book === id; }); return true;
  },
  gbClearPart: function (pw, id, index) {
    auth_(pw); const b = row_('Books', id); if (!b) throw new Error('বই পাওয়া যায়নি।');
    remove_('Questions', function (q) { return q.book === id && q.src === 'book:' + index; });
    delete (b.done || {})[index]; put_('Books', b); return true;
  },
  gbPartAI: function (pw, id, index, per) {
    auth_(pw); const b = row_('Books', id); if (!b) throw new Error('বই পাওয়া যায়নি।');
    const part = (b.parts || [])[index]; if (!part) throw new Error('অধ্যায়/ফাইল পাওয়া যায়নি।');
    const pdf = Utilities.base64Encode(DriveApp.getFileById(part.f).getBlob().getBytes());
    const qs = aiQuestions_('Generate questions based on book "' + b.title + '", file "' + part.n + '".', per || 8, pdf);
    qs.forEach(function (q) { put_('Questions', Object.assign({ id: id_(), section: b.section, subj: b.subj,
      ch: String(index + 1), chname: part.n, book: id, src: 'book:' + index, board: '', year: '' }, q)); });
    b.done = b.done || {}; b.done[index] = (b.done[index] || 0) + qs.length; put_('Books', b);
    return { added: qs.length, chapters: [String(index + 1) + '. ' + part.n] };
  },
  bookToc: function (id, roll, token) {
    studentAccess_(roll, token);
    chargeAi_(roll, 1, true);
    const b = row_('Books', id); if (!b) throw new Error('Book not found.');
    return (b.parts || []).map(function (p, i) { return { n: String(i + 1), title: p.n }; });
  },
  bookLesson: function (id, chapter, part, roll, token) {
    studentAccess_(roll, token);
    chargeAi_(roll, 1, true);
    const b = row_('Books', id); if (!b) throw new Error('Book not found.');
    const p = (b.parts || [])[Number(chapter) - 1]; if (!p) throw new Error('Chapter not found.');
    const pdf = Utilities.base64Encode(DriveApp.getFileById(p.f).getBlob().getBytes());
    const lesson = geminiParts_([
      { text: 'Create a bilingual English-Bengali lesson from "' + p.n + '", part ' +
        part + '. Return JSON {title,part,more,lines:[{en,pron,bn}]}.' },
      { inlineData: { mimeType: 'application/pdf', data: pdf } }
    ], true);
    return lesson;
  },
  guardianView: function (roll, pin) {
    const s = findStudent_(roll);
    if (!s || !verifyPin_(s, pin)) throw new Error('রোল বা PIN ভুল।');
    const copy = cleanStudent_(s);
    return { student: copy, results: OE_ACTIONS.getMyResults(s.roll, 'tk_' + s.roll + pin) };
  }
};

function getSite() {
  const site = site_();
  site.flags = flags_();
  site.aiOn = config_('OE_AI_ON', true) && !!aiKey_();
  site.requireProfile = !!config_('OE_REQUIRE_PROFILE', false);
  return site;
}

function runAction_(name, args) {
  const action = OE_ACTIONS[name];
  if (!action) throw new Error('Unknown action: ' + name);
  return action.apply(null, args);
}
function boot() { return runAction_('boot', arguments); }
function ping() { return runAction_('ping', arguments); }
function hasPassword() { return runAction_('hasPassword', arguments); }
function setPassword() { return runAction_('setPassword', arguments); }
function teacherLogin() { return runAction_('teacherLogin', arguments); }
function changePassword() { return runAction_('changePassword', arguments); }
function saveSite() { return runAction_('saveSite', arguments); }
function savePhoto() { return runAction_('savePhoto', arguments); }
function fastSiteFile() { return runAction_('fastSiteFile', arguments); }
function saveNotices() { return runAction_('saveNotices', arguments); }
function listOpenExams() { return runAction_('listOpenExams', arguments); }
function getExam() { return runAction_('getExam', arguments); }
function saveExam() { return runAction_('saveExam', arguments); }
function setExamOpen() { return runAction_('setExamOpen', arguments); }
function deleteExam() { return runAction_('deleteExam', arguments); }
function submitExam() { return runAction_('submitExam', arguments); }
function getMyResults() { return runAction_('getMyResults', arguments); }
function getMyReview() { return runAction_('getMyReview', arguments); }
function checkStudent() { return runAction_('checkStudent', arguments); }
function saveProfile() { return runAction_('saveProfile', arguments); }
function loadProfile() { return runAction_('loadProfile', arguments); }
function deleteStudent() { return runAction_('deleteStudent', arguments); }
function approveStudents() { return runAction_('approveStudents', arguments); }
function setBlocked() { return runAction_('setBlocked', arguments); }
function setAccess() { return runAction_('setAccess', arguments); }
function teacherData() { return runAction_('teacherData', arguments); }
function setMarks() { return runAction_('setMarks', arguments); }
function setNote() { return runAction_('setNote', arguments); }
function deleteResult() { return runAction_('deleteResult', arguments); }
function getMerit() { return runAction_('getMerit', arguments); }
function sendGuardian() { return runAction_('sendGuardian', arguments); }
function sendMarkSheets() { return runAction_('sendMarkSheets', arguments); }
function listPdfs() { return runAction_('listPdfs', arguments); }
function getPdfQuestions() { return runAction_('getPdfQuestions', arguments); }
function uploadPdf() { return runAction_('uploadPdf', arguments); }
function addPdfLink() { return runAction_('addPdfLink', arguments); }
function setPdfMeta() { return runAction_('setPdfMeta', arguments); }
function deletePdf() { return runAction_('deletePdf', arguments); }
function setPdfQuestions() { return runAction_('setPdfQuestions', arguments); }
function genPdfQuestions() { return runAction_('genPdfQuestions', arguments); }
function genPdfForStudent() { return runAction_('genPdfForStudent', arguments); }
function qbCounts() { return runAction_('qbCounts', arguments); }
function qbList() { return runAction_('qbList', arguments); }
function qbAdd() { return runAction_('qbAdd', arguments); }
function qbDelete() { return runAction_('qbDelete', arguments); }
function qbFromPdf() { return runAction_('qbFromPdf', arguments); }
function aiMakeQuestions() { return runAction_('aiMakeQuestions', arguments); }
function qbAI() { return runAction_('qbAI', arguments); }
function autoExplain() { return runAction_('autoExplain', arguments); }
function setAIKey() { return runAction_('setAIKey', arguments); }
function testAI() { return runAction_('testAI', arguments); }
function askAI() { return runAction_('askAI', arguments); }
function englishAI() { return runAction_('englishAI', arguments); }
function memoryAI() { return runAction_('memoryAI', arguments); }
function studentPdfAI() { return runAction_('studentPdfAI', arguments); }
function listCourses() { return runAction_('listCourses', arguments); }
function getCourse() { return runAction_('getCourse', arguments); }
function saveCourse() { return runAction_('saveCourse', arguments); }
function deleteCourse() { return runAction_('deleteCourse', arguments); }
function gbList() { return runAction_('gbList', arguments); }
function gbQs() { return runAction_('gbQs', arguments); }
function gbSave() { return runAction_('gbSave', arguments); }
function gbAddFolder() { return runAction_('gbAddFolder', arguments); }
function gbAddPart() { return runAction_('gbAddPart', arguments); }
function gbDelete() { return runAction_('gbDelete', arguments); }
function gbClearPart() { return runAction_('gbClearPart', arguments); }
function gbPartAI() { return runAction_('gbPartAI', arguments); }
function bookToc() { return runAction_('bookToc', arguments); }
function bookLesson() { return runAction_('bookLesson', arguments); }
function guardianView() { return runAction_('guardianView', arguments); }
