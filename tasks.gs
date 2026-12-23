// Daniel Assistant — משימות + דוח שבועי (קובץ רביעי באותו פרויקט Apps Script)
// עדכון 17.12.2026 (סבב 2): תאריכי יעד משיחות, איש קשר ותחום לפי טלפון, איחוד רק לאותו טלפון, סינון אירועי יומן חוזרים/אוטומטיים
// עדכון 23.12.2026: אירועי יומן נכנסים ומוצגים בדף עד שנה קדימה וגם בתשובת הבוט ל"מה המשימות שלי" (סיכומי הבוקר/ערב והדוח השבועי נשארים עם 7 הימים הקרובים)
// המשימות נשמרות בגיליון גוגל "משימות – העוזר האישי" (נוצר אוטומטית בדרייב).
// דף הסימון: כתובת ה-Web App + ?p=tasks&k=<TASKS_KEY>  (המפתח נוצר אוטומטית ונשמר במאפייני הסקריפט)

const TASKS_SHEET_NAME = 'משימות – העוזר האישי';
const TASK_COLS = ['id', 'created', 'title', 'area', 'contact', 'phone', 'owner', 'due', 'status',
                   'note', 'source', 'weeks', 'updated', 'doneAt', 'ref', 'time'];
const TASK_AREAS = ['הרצל בוטיק', 'פסגות העמק', 'סכנין', 'טאבונוצי', 'RETAIN', 'אישי', 'אחר'];
const TASK_STATUSES = ['open', 'progress', 'done', 'postponed', 'cancelled'];
// כתובת קבועה של דף המשימות (GitHub Pages). המפתח מתווסף אחרי # ולא נשלח לשום שרת.
const TASKS_PUBLIC_URL = 'https://danital180-cell.github.io/tasks/';

// ---------- גיליון ----------
function tasksSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('TASKS_SHEET');
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(TASKS_SHEET_NAME);
    props.setProperty('TASKS_SHEET', ss.getId());
    const sh0 = ss.getSheets()[0];
    sh0.setName('משימות');
    sh0.getRange(1, 1, sh0.getMaxRows(), TASK_COLS.length).setNumberFormat('@'); // טקסט: שומר 0 בטלפונים
    sh0.getRange(1, 1, 1, TASK_COLS.length).setValues([TASK_COLS]).setFontWeight('bold');
    sh0.setFrozenRows(1);
    sh0.setRightToLeft(true);
  }
  const sh = ss.getSheetByName('משימות') || ss.getSheets()[0];
  const hc = sh.getRange(1, TASK_COLS.length); // עמודת שעה (time) – נוספה מאוחר יותר
  if (hc.getValue() !== TASK_COLS[TASK_COLS.length - 1]) hc.setValue(TASK_COLS[TASK_COLS.length - 1]).setFontWeight('bold');
  return sh;
}
function tasksKey_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('TASKS_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 20); props.setProperty('TASKS_KEY', k); }
  return k;
}
function tasksAll_() {
  const sh = tasksSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, TASK_COLS.length).getValues();
  return rows.map(function (r, i) {
    const t = { row: i + 2 };
    TASK_COLS.forEach(function (c, j) {
      let v = r[j];
      if (c === 'due') v = dueStr_(v);
      else if (v instanceof Date) v = v.toISOString();
      t[c] = v === '' ? '' : v;
    });
    t.weeks = Number(t.weeks) || 0;
    return t;
  });
}
// תאריך יעד תמיד כטקסט YYYY-MM-DD בשעון ישראל (תיקון: תאריך שנשמר כ-ISO הוזז ביום)
function dueStr_(v) {
  if (v === '' || v === null || v === undefined) return '';
  const tz = 'Asia/Jerusalem';
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v);
  if (/^\d{4}-\d{2}-\d{2}T/.test(s)) { const d = new Date(s); if (!isNaN(d)) return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }
  return s.slice(0, 10);
}
function taskWrite_(t) {
  const sh = tasksSheet_();
  t.due = dueStr_(t.due);
  const vals = TASK_COLS.map(function (c) { return t[c] === undefined ? '' : t[c]; });
  const row = t.row || sh.getLastRow() + 1;
  const rng = sh.getRange(row, 1, 1, TASK_COLS.length);
  rng.setNumberFormat('@'); // טקסט – כדי שגוגל לא יהפוך תאריכים/טלפונים
  rng.setValues([vals]);
  if (!t.row) t.row = row;
}
function weekStart_(d) { // יום ראשון 00:00 של השבוע (שעון ישראל)
  const tz = 'Asia/Jerusalem';
  const day = Number(Utilities.formatDate(d, tz, 'u')) % 7; // 1=שני...7=ראשון → 0=ראשון
  const s = new Date(d.getTime() - day * 86400000);
  return new Date(Utilities.formatDate(s, tz, 'yyyy-MM-dd') + 'T00:00:00' + Utilities.formatDate(s, tz, 'XXX'));
}

// ---------- פעולות לבוט ----------
// השוואת כותרות: בלי רווחים כפולים, סימני פיסוק ו-✅/❌
function normTitle_(s) {
  return String(s || '').replace(/^[✅❌]\s*/, '').replace(/[\s\-–—_.,:;!?"'״׳()]+/g, ' ').trim().toLowerCase();
}
function isActive_(t) { return t.status !== 'done' && t.status !== 'cancelled'; }


// ---------- זיהוי כפילויות חכם למשימות משיחות ----------
const DUP_STOP_ = ['לשלוח','לבדוק','לחזור','לדבר','להתקשר','לסגור','לקבוע','לתאם','להגיע','לוודא','לעדכן','להעביר','ללקוח','פגישה','פגישת','שיחה','משימה','אצל','עם','את','של','על','אל','או','גם','כל','לא','יום','היום','מחר','הלקוח','לקוח','בנושא','נושא','החדש','החדשה','מחליף','מחליפה','ולקבל','ולדאוג','שלו','שלה','אחרי','לפני','בשעה','כולל'];
function dupTokens_(s) {
  const out = {};
  normTitle_(s).split(' ').forEach(function (w) {
    w = w.replace(/^[והבלמכש]{1,2}(?=.{3,})/, function (m) { return w.length - m.length >= 3 ? '' : m; });
    if (w.length >= 3 && DUP_STOP_.indexOf(w) < 0 && !/^\d+$/.test(w)) out[w] = true;
  });
  return out;
}
// מחפש משימה פעילה קיימת שנראית אותה משימה: אותו יום יעד + מילה מזהה משותפת (שם/נושא)
function findSimilarTask_(all, p) {
  if (!p.due) return null;
  const mine = dupTokens_(p.title);
  let best = null, bestScore = 0;
  all.forEach(function (t) {
    if (!isActive_(t) || t.due !== p.due) return;
    const theirs = dupTokens_(t.title + ' ' + (t.contact || ''));
    let shared = 0;
    Object.keys(mine).forEach(function (w) { if (theirs[w]) shared++; });
    const samePhone = p.phone && t.phone && String(p.phone) === String(t.phone);
    // תיקון 17.12.2026: משימה משיחה עם טלפון מתאחדת רק עם משימה של אותו טלפון (לא עם ליד אחר שיש לו מילים דומות)
    if (p.phone && !samePhone) return;
    const score = shared + (samePhone ? 1 : 0);
    if (shared >= 1 && score > bestScore) { best = t; bestScore = score; }
  });
  return best;
}
// הוספת עדכון למשימה בלי נעילה (הקורא כבר מחזיק נעילה). מחזיר false אם אותו טקסט כבר קיים.
function updAppend_(taskId, text, date, time) {
  text = String(text || '').slice(0, 500);
  const dup = updAll_().some(function (u) { return u.taskId === taskId && u.text === text; });
  if (dup) return false;
  const now = new Date().toISOString();
  const sh = updSheet_();
  const start = Math.max(sh.getLastRow(), 1) + 1;
  sh.getRange(start, 1, 1, UPD_COLS.length).setNumberFormat('@')
    .setValues([['u' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), taskId, now, date || '', time || '', text]]);
  return true;
}

// ---------- מפתח שיחה + תאריך ברירת מחדל (תיקון 17.12.2026) ----------
// מפתח שיחה = טלפון + תאריך + שעת השיחה, בלי החתימה של נוסח המשימה (שמשתנה כשהשיחה מסוכמת שוב).
// נלקח מה-ref (call:טלפון:תאריך:HH:MM:hash) או, אם ה-ref הוחלף באירוע יומן, מההערה ("שיחה 16.12.2026 09:49 · 050...").
function callKey_(ref) {
  const m = String(ref || '').match(/^call:([^:]*):(\d{4}-\d{2}-\d{2}):(\d{2}):(\d{2})/);
  return m ? 'call:' + m[1] + ':' + m[2] + ':' + m[3] + ':' + m[4] : '';
}
function callKeyOf_(t) {
  const k = callKey_(t.ref);
  if (k) return k;
  if (t.source !== 'שיחות') return '';
  const m = String(t.note || '').match(/^שיחה (\d{2})\.(\d{2})\.(\d{4}) (\d{2}):(\d{2}) · (\S+)/);
  return m ? 'call:' + m[6] + ':' + m[3] + '-' + m[2] + '-' + m[1] + ':' + m[4] + ':' + m[5] : '';
}
function todayIL_() { return Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd'); }

// ---------- תאריך יעד, איש קשר ותחום למשימות משיחות (תיקון 17.12.2026, סבב 2) ----------
function ymdAddYear_(d) { return (Number(d.slice(0, 4)) + 1) + d.slice(4); }
function ymdDaysBetween_(a, b) { return Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 86400000); }
function callDateOf_(p) {
  const m = String(p.ref || '').match(/^call:[^:]*:(\d{4}-\d{2}-\d{2}):/);
  if (m) return m[1];
  const n = String(p.note || '').match(/^שיחה (\d{2})\.(\d{2})\.(\d{4}) /);
  return n ? n[3] + '-' + n[2] + '-' + n[1] : '';
}
// תאריך יעד משיחה: שנה שגויה (תאריך הרבה לפני השיחה) → השנה הבאה; תאריך שכבר עבר → היום שבו נכנסה.
// התאריך המקורי נשמר בהערה.
function fixCallDue_(p) {
  const d0 = String(p.due || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d0)) { p.due = ''; return; }
  const today = todayIL_();
  const call = callDateOf_(p);
  let d = d0;
  if (call && d < call && ymdDaysBetween_(d, call) > 60 && ymdAddYear_(d) >= call) d = ymdAddYear_(d);
  if (d < today) d = today;
  if (d !== d0) {
    p.due = d;
    p.note = String(p.note || '') + '\nתאריך יעד מהשיחה: ' + d0.slice(8, 10) + '.' + d0.slice(5, 7) + '.' + d0.slice(0, 4) + ' (עודכן ל-' + d.slice(8, 10) + '.' + d.slice(5, 7) + ')';
  }
}
// ניקוי שם איש קשר מהתמלול: מוריד הערות כמו "(השם לא בטוח בתמלול)" ומדלג על תיאורים בלי שם.
function cleanContact_(s) {
  s = String(s || '').replace(/\s+/g, ' ').trim();
  s = s.replace(/\(([^)]*)\)/g, function (m, inner) {
    return (inner.length > 15 || /לא בטוח|לא ודאי|לא ידוע|לא ברור|השם|תמלול|איות|המשך|כנראה|נראה|0\d{7,}/.test(inner)) ? '' : m;
  }).replace(/\s+/g, ' ').replace(/[\s,–\-]+$/, '').trim();
  if (!s || s === '—') return '';
  if (/לא ברור|לא ידוע|זהות|השם לא|אותו |אותה |מענה קולי|מוקד|שיחה אישית|^הלקוח|^לקוח|^הלקוחה|^לקוחה|^ליד(\s|$|[–\-])|^בני הזוג|^אישה |^איש |^המתקשר|^הפונה|^אחר(\s|$|[–\-])/.test(s)) return '';
  if (s.length > 40) { const cut = s.slice(0, 40); const sp = Math.max(cut.lastIndexOf(','), cut.lastIndexOf(' ')); s = (sp > 15 ? cut.slice(0, sp) : cut).replace(/[\s,]+$/, ''); }
  return s;
}
// מה שכבר ידוע על הטלפון מהמשימות הקיימות: התחום הנפוץ (בלי "אחר") ואיש הקשר האחרון
function phoneInfo_(all, phone) {
  const counts = {};
  let contact = '', contactAt = '';
  all.forEach(function (t) {
    if (!t.phone || String(t.phone) !== String(phone)) return;
    if (t.status !== 'cancelled' && t.area && t.area !== 'אחר') counts[t.area] = (counts[t.area] || 0) + 1;
    if (t.contact && String(t.created) >= contactAt) { contact = t.contact; contactAt = String(t.created); }
  });
  let top = '', topN = 0;
  Object.keys(counts).forEach(function (a) { if (counts[a] > topN) { top = a; topN = counts[a]; } });
  return { area: top, areaN: topN, counts: counts, contact: contact };
}

// batchCallKeys (לא חובה): שיחות שכבר נוספו בריצת הייבוא הנוכחית.
// משיחה אחת מותר שייכנסו כמה משימות באותה ריצה; בריצה מאוחרת יותר אותה שיחה לא נכנסת שוב.
function addTask_(p, batchCallKeys) {
  p = p || {};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {}
  try {
    return addTaskLocked_(p, batchCallKeys);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
function addTaskLocked_(p, batchCallKeys) {
  const all = tasksAll_();
  if (p.ref) { // מניעת כפילות (למשל אירוע יומן שכבר נוסף)
    const ex = all.filter(function (t) { return t.ref && t.ref === p.ref; })[0];
    if (ex) return { task: ex, duplicate: true };
  }
  // מניעת כפילות לשיחות: אותה שיחה (טלפון + תאריך + שעה) כבר נכנסה בריצה קודמת – בכל סטטוס, גם בוצע/בוטל
  const ck = callKey_(p.ref);
  if (ck && !(batchCallKeys && batchCallKeys[ck])) {
    const sameCall = all.filter(function (t) { return callKeyOf_(t) === ck; })[0];
    if (sameCall) return { task: sameCall, duplicate: true, sameCall: true };
  }
  // משימה משיחה: תיקון תאריך יעד, איש קשר ותחום לפי מה שכבר ידוע על הטלפון
  if (p.source === 'שיחות') {
    fixCallDue_(p);
    p.contact = cleanContact_(p.contact);
    if (p.phone) {
      const info = phoneInfo_(all, p.phone);
      if (!p.contact && info.contact) p.contact = info.contact;
      if (info.area) {
        const mine = (p.area && p.area !== 'אחר') ? (info.counts[p.area] || 0) : -1;
        // "אחר"/ריק → התחום הידוע; תחום אחר → מתחלף רק אם התחום הידוע הופיע לפחות פעמיים ויותר ממנו
        if (mine < 0 || (p.area !== info.area && info.areaN >= 2 && info.areaN > mine)) p.area = info.area;
      }
    }
  }
  // מניעת כפילות לפי כותרת: כבר יש משימה פעילה עם אותה כותרת
  const nt = normTitle_(p.title);
  if (nt) {
    // (23.12.2026: אירוע יומן רחוק בתאריך אחר לא נחשב כפילות, אחרת משימה חדשה עם אותו שם הייתה נבלעת בו)
    const today0 = todayYmd_();
    const same = all.filter(function (t) {
      return isActive_(t) && normTitle_(t.title) === nt && !(farCalendar_(t, today0) && t.due !== p.due);
    })[0];
    if (same) {
      // אם זה אירוע יומן ולמשימה הקיימת אין קישור – מחברים ביניהם
      if (p.ref && !same.ref) {
        same.ref = p.ref;
        if (p.due) same.due = p.due;
        same.updated = new Date().toISOString();
        taskWrite_(same);
      }
      return { task: same, duplicate: true };
    }
  }
  // משימה שנוצרה משיחה: אם כבר יש משימה דומה באותו יום – לא יוצרים כפילות, מצרפים כעדכון למשימה הקיימת
  if (p.source === 'שיחות') {
    const sim = findSimilarTask_(all, p);
    if (sim) {
      const m = String(p.note || '').match(/^שיחה (\d{2}\.\d{2}\.\d{4}) (\d{2}:\d{2})/);
      const head = m ? 'מהשיחה ב-' + m[1].slice(0, 5) + ' ' + m[2] + ': ' : 'מהשיחה: ';
      try { updAppend_(sim.id, head + String(p.title || ''), '', ''); } catch (e) { console.log('merge update failed', e); }
      // (תיקון 17.12.2026: לא כותבים טלפון של שיחה על משימה אחרת)
      if (p.ref && !sim.ref) { /* לא מחברים ref: ref של שיחה אינו אירוע יומן */ }
      sim.updated = new Date().toISOString();
      taskWrite_(sim);
      return { task: sim, duplicate: true, merged: true };
    }
  }
  const now = new Date().toISOString();
  const t = {
    id: 't' + Utilities.getUuid().replace(/-/g, '').slice(0, 8),
    created: now,
    title: String(p.title || '').slice(0, 200),
    area: TASK_AREAS.indexOf(p.area) >= 0 ? p.area : 'אחר',
    contact: String(p.contact || '').slice(0, 60), phone: p.phone || '', owner: p.owner || '',
    due: p.due || todayIL_(), time: p.time || '', // בלי תאריך → היום שבו נכנסה
    status: TASK_STATUSES.indexOf(p.status) >= 0 ? p.status : 'open',
    note: p.note || '', source: p.source || 'daniel',
    weeks: 0, updated: now, doneAt: p.status === 'done' ? now : '', ref: p.ref || '',
  };
  if (!t.title) return { error: 'empty title' };
  taskWrite_(t);
  return { task: t };
}

// משימות פתוחות (אופציונלי: לפי איש קשר / אחראי)
function listTasks_(p) {
  p = p || {};
  syncFromCalendar_();
  const q = String(p.query || '').trim();
  // שאלה ישירה לבוט מגיעה תמיד עם query (גם ריק) → הכול, עד שנה קדימה. סיכומי בוקר/ערב באים בלי query → בלי אירועי יומן רחוקים.
  const asked = p.query !== undefined, today = todayYmd_();
  let list = tasksAll_().filter(function (t) { return ['open', 'progress', 'postponed'].indexOf(t.status) >= 0 && (asked || !farCalendar_(t, today)); });
  if (q) list = list.filter(function (t) { return (t.contact + ' ' + t.owner + ' ' + t.title + ' ' + t.area).indexOf(q) >= 0; });
  // מיון לפי תאריך ושעה (בלי תאריך – בסוף), כדי שה-30 שמוצגות יהיו המוקדמות ביותר
  list.sort(function (a, b) {
    const ka = (String(a.due || '').slice(0, 10) || '9999-99-99') + ' ' + (a.time || '99:99');
    const kb = (String(b.due || '').slice(0, 10) || '9999-99-99') + ' ' + (b.time || '99:99');
    return ka < kb ? -1 : ka > kb ? 1 : 0;
  });
  // limit: ברירת מחדל 30 (תצוגה בוואטסאפ). בדיקות פנימיות מבקשות מספר גדול יותר.
  // שאלה ישירה: כמה שנכנס בהודעת וואטסאפ אחת (עד 4000 תווים). מה שלא נכנס נספר ב-total, והבוט כותב "…ועוד N" עם קישור לדף.
  const limit = asked && !p.limit ? fitWhatsApp_(list) : Math.max(1, Math.min(Number(p.limit) || 30, 500));
  return { items: list.slice(0, limit), total: list.length, url: tasksPageUrl_(p.base) };
}

// כמה משימות מתחילת הרשימה נכנסות בהודעה אחת, לפי אורך השורה שהבוט כותב לכל משימה
function fitWhatsApp_(list) {
  let left = 3500, n = 0;
  while (n < list.length) {
    const t = list[n];
    left -= String(t.title).length + (t.contact ? String(t.contact).length + 6 : 0) + (t.owner ? String(t.owner).length + 3 : 0) + 34;
    if (left < 0) break;
    n++;
  }
  return Math.max(1, n);
}

// סימון משימה כבוצעה מהוואטסאפ ("סיימתי עם הספק"): מחפש במשימות הפתוחות
function doneTask_(p) {
  p = p || {};
  const words = String(p.query || '').trim().split(/\s+/).filter(function (w) { return w.length > 1; });
  if (!words.length) return { matches: [] };
  const open = listTasks_({ query: '', limit: 500 }).items;
  const hit = open.filter(function (t) {
    const hay = t.title + ' ' + t.contact + ' ' + t.owner;
    return words.every(function (w) { return hay.indexOf(w) >= 0; });
  });
  if (hit.length !== 1) return { matches: hit.slice(0, 5) };
  const t = hit[0];
  t.status = p.status && TASK_STATUSES.indexOf(p.status) >= 0 ? p.status : 'done';
  t.updated = new Date().toISOString();
  t.doneAt = t.status === 'done' ? t.updated : '';
  taskWrite_(t);
  syncCalendar_(t);
  return { task: t };
}

// סיכום לשבוע הנוכחי + קישור לדף
function weeklySummary_(p) {
  p = p || {};
  syncFromCalendar_();
  const ws = weekStart_(new Date()).toISOString();
  const today = todayYmd_();
  const all = tasksAll_();
  const week = all.filter(function (t) {
    if (farCalendar_(t, today)) return false; // אירוע יומן רחוק (מעל 7 ימים) לא נספר בדוח השבועי
    const active = ['open', 'progress', 'postponed'].indexOf(t.status) >= 0;
    return active || t.created >= ws || (t.doneAt && t.doneAt >= ws) || t.updated >= ws;
  });
  const c = { total: week.length, done: 0, progress: 0, open: 0, postponed: 0, cancelled: 0, stuck: 0, waiting: 0 };
  week.forEach(function (t) {
    c[t.status] = (c[t.status] || 0) + 1;
    if (t.weeks >= 2 && t.status !== 'done' && t.status !== 'cancelled') c.stuck++;
    if (t.owner && t.status !== 'done' && t.status !== 'cancelled') c.waiting++;
  });
  return { counts: c, url: tasksPageUrl_(p.base) };
}

function tasksPageUrl_(base) {
  if (TASKS_PUBLIC_URL) return TASKS_PUBLIC_URL + '#k=' + tasksKey_();
  base = base || ScriptApp.getService().getUrl() || '';
  return base + '?p=tasks&k=' + tasksKey_();
}

// סגירת שבוע (יום ראשון בבוקר): משימות שלא הסתיימו עוברות לשבוע הבא ומונה הדחיות עולה
function closeWeek_() {
  const ws = weekStart_(new Date()).toISOString();
  const today = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  let moved = 0;
  tasksAll_().forEach(function (t) {
    if (['open', 'progress', 'postponed'].indexOf(t.status) >= 0 && t.created < ws) {
      if (t.due && t.due > today) return; // תאריך עתידי – המשימה לא נדחתה
      if (t.source === 'calendar' && t.status === 'open' && t.due) return; // אירוע יומן נסגר לבד כשמועדו עובר – לא נספר כנדחה
      t.weeks = (Number(t.weeks) || 0) + 1;
      if (t.status === 'postponed') t.status = 'open';
      t.updated = new Date().toISOString();
      taskWrite_(t);
      moved++;
    }
  });
  const open = listTasks_({ limit: 500 }).items;
  return { moved: moved, open: open };
}

// להרצה ידנית פעם אחת: מאפס את מונה "נדחה" שנצבר בטעות במשימות עם תאריך עתידי
function resetFutureWeeks() {
  const today = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  let n = 0;
  tasksAll_().forEach(function (t) {
    if (['open', 'progress', 'postponed'].indexOf(t.status) >= 0 && t.due && t.due > today && t.weeks) {
      t.weeks = 0;
      t.updated = new Date().toISOString();
      taskWrite_(t);
      n++;
    }
  });
  Logger.log('אופסו: ' + n);
  return n;
}

// ---------- רשימת קניות אחת (לשונית "קניות" באותו גיליון) ----------
// כל מוצר שייך לקטגוריה (עמודה cat) ויש לו מקום בתוך הקטגוריה (עמודה ord).
// רשימת הקטגוריות וסדרן נשמרות במאפייני הסקריפט (SHOP_CATS). "כללי" תמיד קיימת ותמיד אחרונה.
// מוצר חדש מקבל קטגוריה לבד: קודם לפי מה שלמדנו (מוצר שהעברת פעם לקטגוריה אחרת), ואחר כך לפי מילון מילים.
const SHOP_SHEET_NAME = 'קניות';
const SHOP_COLS = ['id', 'item', 'done', 'created', 'updated', 'cat', 'ord'];
const SHOP_GENERAL = 'כללי';
const SHOP_DEFAULT_CATS = ['ירקות ופירות', 'מוצרי חלב וביצים', 'בשר, עוף ודגים', 'לחם ומאפים', 'מזווה ובישול',
  'חטיפים ומתוקים', 'משקאות', 'קפואים', 'חד פעמי', 'ניקיון ובית', SHOP_GENERAL];
const SHOP_RULES = {
  'חד פעמי': ['חד פעמי', 'חדפ', 'כוסות', 'כוס', 'צלחות', 'כפיות', 'מזלגות', 'סכינים', 'סכום', 'מפיות', 'קערות',
    'תבניות', 'תבנית', 'נייר כסף', 'נייר אפייה', 'ניילון נצמד', 'מגשים', 'קשיות', 'מפה חד'],
  'ניקיון ובית': ['נייר טואלט', 'טואלט', 'מגבות נייר', 'נייר סופג', 'טישו', 'סקוטש', 'ספוג', 'ספוגים', 'סבון',
    'אקונומיקה', 'נוזל כלים', 'סנו', 'מרכך', 'כביסה', 'אבקת כביסה', 'שקיות', 'שקית', 'סוללה', 'סוללות', 'נורה',
    'נורות', 'מטהר', 'שמפו', 'משחת שיניים', 'מברשת', 'דאודורנט', 'חיתולים', 'מגבונים', 'סמרטוט', 'מטאטא', 'מנקה'],
  'משקאות': ['מים', 'מיים', 'שתייה', 'שתיה', 'בירה', 'יין', 'יינות', 'תירוש', 'קולה', 'ספרייט', 'פאנטה', 'מיץ',
    'סודה', 'פטל', 'וודקה', 'ערק', 'וויסקי', 'ויסקי', 'נביעות', 'שוופס', 'בקבוקים', 'בקבוק', 'משקה', 'משקאות'],
  'בשר, עוף ודגים': ['בשר', 'בשר קפוא', 'עוף', 'עופות', 'חזה', 'שניצל', 'שניצלים', 'כרעיים', 'שוקיים', 'פרגית',
    'פרגיות', 'קבב', 'נקניק', 'נקניקיות', 'המבורגר', 'דג', 'דגים', 'סלמון', 'אמנון', 'בורי', 'לברק', 'הודו', 'כבד',
    'טחון', 'אנטריקוט', 'צלעות', 'צלי', 'אסאדו', 'שווארמה', 'כנפיים'],
  'קפואים': ['קפוא', 'קפואה', 'קפואים', 'גלידה', 'גלידות', 'שלגון', 'ארטיק', 'אדממה', 'בצק עלים', 'מלאווח', 'גחנון'],
  'לחם ומאפים': ['לחם', 'לחמני', 'לחמניות', 'פיתה', 'פיתות', 'חלה', 'חלות', 'באגט', 'בגט', 'טורטיה', 'לאפה',
    'עוגה', 'עוגות', 'רוגלך', 'קרואסון', 'בורקס', 'מאפה', 'מאפים'],
  'מוצרי חלב וביצים': ['חלב', 'יוגורט', 'יוגורטים', 'גבינה', 'גבינות', 'גבינת', 'קוטג', 'שמנת', 'חמאה', 'מעדן',
    'מעדנים', 'מילקי', 'באדי', 'ביצים', 'ביצה', 'לבן', 'לבנה', 'אשל', 'גיל', 'דנונה', 'פודינג', 'יופלה', 'מוצרלה',
    'בולגרית', 'צפתית', 'קשקבל'],
  'חטיפים ומתוקים': ['חטיף', 'חטיפים', 'וופל', 'וופלים', 'ופלים', 'ביסלי', 'במבה', 'שוקולד', 'סוכריות', 'סוכריה',
    'עוגיות', 'עוגיה', 'קרקר', 'קרקרים', 'ציפס', 'פופקורן', 'גרעינים', 'מסטיק', 'אפרופו', 'דובונים', 'מרשמלו', 'חלבה'],
  'מזווה ובישול': ['קמח', 'אורז', 'פסטה', 'ספגטי', 'אטריות', 'קוסקוס', 'בורגול', 'עדשים', 'שעועית', 'שועעית',
    'חומוס', 'שמן', 'סוכר', 'מלח', 'תבלין', 'תבלינים', 'פפריקה', 'פלפל שחור', 'פלפל חריף', 'פלפל מתוק יבש', 'כמון',
    'כורכום', 'אורגנו', 'רוטב', 'קטשופ', 'מיונז', 'חרדל', 'טחינה', 'שקדי מרק', 'קרוטונים', 'שימורים', 'טונה', 'רסק',
    'קפה', 'תה', 'ריבה', 'דבש', 'קורנפלקס', 'דגני', 'שיבולת', 'חמין', 'אבקת מרק', 'מרק', 'ציר', 'פירורי לחם',
    'שמרים', 'אבקת אפייה', 'וניל', 'קקאו', 'שקדים', 'אגוזים', 'צימוקים', 'תמרים', 'זיתים', 'מלפפון חמוץ',
    'חמוצים', 'חומץ', 'סילאן'],
  'ירקות ופירות': ['ירק', 'ירקות', 'בצל', 'בצלים', 'שום', 'תפוא', 'תפוח אדמה', 'תפוחי אדמה', 'בטטה', 'מלפפון',
    'מלפפונים', 'עגבני', 'גזר', 'חסה', 'גמבה', 'פלפל', 'פלפלים', 'כרוב', 'קישוא', 'קישואים', 'חציל', 'חצילים',
    'פטרוזיליה', 'כוסברה', 'שמיר', 'נענע', 'בזיליקום', 'סלרי', 'לימון', 'לימונים', 'פירות', 'פרי', 'תפוח',
    'תפוחים', 'בננה', 'בננות', 'תפוז', 'תפוזים', 'ענבים', 'אבטיח', 'מלון', 'אבוקדו', 'תות', 'תותים', 'אגס', 'אגסים',
    'קלמנטינה', 'קלמנטינות', 'צנון', 'סלק', 'פטריות', 'ברוקולי', 'כרובית', 'תירס', 'דלעת', 'אפרסק', 'שזיף',
    'מנגו', 'קיווי', 'רימון']
};

function shopSheet_() {
  const ss = tasksSheet_().getParent();
  let sh = ss.getSheetByName(SHOP_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHOP_SHEET_NAME);
    sh.getRange(1, 1, sh.getMaxRows(), SHOP_COLS.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, SHOP_COLS.length).setValues([SHOP_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  } else if (String(sh.getRange(1, 6).getValue()) !== 'cat') { // לשונית ישנה עם 5 עמודות → מוסיפים cat + ord
    sh.getRange(1, 6, sh.getMaxRows(), 2).setNumberFormat('@');
    sh.getRange(1, 6, 1, 2).setValues([['cat', 'ord']]).setFontWeight('bold');
  }
  return sh;
}
function shopNorm_(s) {
  return String(s || '').toLowerCase().replace(/[^֐-׿a-z0-9]+/g, ' ').trim();
}
function shopAll_() {
  const sh = shopSheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SHOP_COLS.length).getValues().map(function (r, i) {
    const o = Number(r[6]);
    return { id: String(r[0]), item: String(r[1]), done: String(r[2]) === '1', created: String(r[3]),
      cat: String(r[5] || '').trim(), ord: isNaN(o) || r[6] === '' ? null : o, row: i + 2 };
  }).filter(function (x) { return x.id && x.item; });
}

// ---- קטגוריות ----
function shopCats_() {
  let cats = null;
  try { cats = JSON.parse(PropertiesService.getScriptProperties().getProperty('SHOP_CATS') || 'null'); } catch (e) { cats = null; }
  if (!Array.isArray(cats) || !cats.length) cats = SHOP_DEFAULT_CATS.slice();
  cats = cats.filter(function (c) { return c && c !== SHOP_GENERAL; });
  cats.push(SHOP_GENERAL);
  return cats;
}
function shopSaveCats_(cats) {
  const clean = [], seen = {};
  (cats || []).forEach(function (c) {
    c = String(c || '').replace(/\s+/g, ' ').trim().slice(0, 30);
    if (!c || c === SHOP_GENERAL || seen[c]) return;
    seen[c] = true; clean.push(c);
  });
  clean.push(SHOP_GENERAL);
  PropertiesService.getScriptProperties().setProperty('SHOP_CATS', JSON.stringify(clean));
  return clean;
}
// שם קטגוריה שהשתנה / נמחקה → לאן היא עברה (כדי שהמילון והזיכרון ימשיכו לעבוד אחרי שינוי שם)
function shopAliases_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('SHOP_CAT_ALIAS') || '{}') || {}; } catch (e) { return {}; }
}
function shopResolveCat_(c, cats, alias) {
  for (let i = 0; i < 10 && c; i++) {
    if (cats.indexOf(c) >= 0) return c;
    c = alias[c];
  }
  return SHOP_GENERAL;
}
function shopGuessNorm_(s) {
  return String(s || '').toLowerCase().replace(/["'`״׳]/g, '').replace(/[^֐-׿a-z0-9]+/g, ' ').trim();
}
function shopLearnKey_(item) { return 'shopL:' + shopGuessNorm_(item).slice(0, 80); }
function shopLearn_(item, cat) {
  const k = shopLearnKey_(item);
  if (k.length > 6) PropertiesService.getScriptProperties().setProperty(k, cat);
}
// ניחוש קטגוריה לפי מילים: המילה הראשונה במוצר שמתאימה קובעת (בעברית שם המוצר בא קודם),
// ובאותה מילה – מילת המפתח הארוכה יותר (למשל "פלפל חריף" לפני "פלפל"). אות שימוש אחת בהתחלה (ו/ה/ב/ל/מ/ש/כ) מותרת.
function shopRuleGuess_(item) {
  const w = shopGuessNorm_(item).split(' ').filter(String);
  const wm = function (word, kw, first) {
    if (word.indexOf(kw) === 0) return true;
    return first && /^[והבלמשכ]/.test(word) && word.slice(1).indexOf(kw) === 0;
  };
  let best = null;
  Object.keys(SHOP_RULES).forEach(function (cat) {
    SHOP_RULES[cat].forEach(function (kw) {
      const kws = shopGuessNorm_(kw).split(' ');
      for (let i = 0; i < w.length; i++) {
        if (best && i > best.i) break;
        let ok = true;
        for (let j = 0; j < kws.length && ok; j++) ok = i + j < w.length && wm(w[i + j], kws[j], j === 0);
        if (ok) {
          if (!best || i < best.i || (i === best.i && kw.length > best.len)) best = { i: i, len: kw.length, cat: cat };
          break;
        }
      }
    });
  });
  return best ? best.cat : SHOP_GENERAL;
}
function shopGuess_(item, cats, alias) {
  const learned = PropertiesService.getScriptProperties().getProperty(shopLearnKey_(item));
  if (learned) {
    const c = shopResolveCat_(learned, cats, alias);
    if (c !== SHOP_GENERAL || learned === SHOP_GENERAL) return c;
  }
  return shopResolveCat_(shopRuleGuess_(item), cats, alias);
}
// כותב את עמודות cat + ord לכל השורות ששונו (קריאה + כתיבה אחת)
function shopWriteCatOrd_(sh, changed) {
  if (!changed.length) return;
  const n = sh.getLastRow();
  if (n < 2) return;
  const rng = sh.getRange(2, 6, n - 1, 2);
  const vals = rng.getValues();
  changed.forEach(function (x) {
    if (x.row >= 2 && x.row - 2 < vals.length) vals[x.row - 2] = [x.cat, String(x.ord)];
  });
  rng.setNumberFormat('@').setValues(vals);
}
// מוצרים בלי קטגוריה / בלי מקום (למשל מלפני השינוי) מקבלים אותם עכשיו, ונשמרים
function shopFill_(all, cats) {
  const alias = shopAliases_(), changed = [], max = {};
  all.forEach(function (x) {
    const rc = x.cat ? shopResolveCat_(x.cat, cats, alias) : '';
    if (x.cat && rc !== x.cat) { x.cat = rc; changed.push(x); }
    if (x.cat && x.ord !== null) max[x.cat] = Math.max(max[x.cat] === undefined ? -1 : max[x.cat], x.ord);
  });
  all.forEach(function (x) {
    let ch = false;
    if (!x.cat) { x.cat = shopGuess_(x.item, cats, alias); ch = true; }
    if (x.ord === null) { max[x.cat] = (max[x.cat] === undefined ? -1 : max[x.cat]) + 1; x.ord = max[x.cat]; ch = true; }
    if (ch && changed.indexOf(x) < 0) changed.push(x);
  });
  return changed;
}
function shopOut_() {
  const cats = shopCats_();
  return {
    cats: cats,
    items: shopAll_().map(function (x) {
      return { id: x.id, item: x.item, done: x.done, created: x.created, cat: x.cat || SHOP_GENERAL, ord: x.ord === null ? 9999 : x.ord };
    })
  };
}
function shopAuth_(key) { if (key !== tasksKey_()) throw new Error('denied'); }
function shopLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function shopPageList(key) {
  shopAuth_(key);
  return shopLock_(function () {
    const all = shopAll_();
    shopWriteCatOrd_(shopSheet_(), shopFill_(all, shopCats_()));
    return shopOut_();
  });
}

// מוסיף מוצר אחד או כמה (מופרדים בפסיק / שורה חדשה). מוצר שכבר ברשימה לא מוכפל;
// מוצר שכבר סומן כנקנה חוזר להיות פתוח. cat (לא חובה) = הקטגוריה שנבחרה בדף; בלי cat – ניחוש אוטומטי.
function shopPageAdd(key, text, cat) {
  shopAuth_(key);
  const parts = String(text || '').split(/[\n,،]+/).map(function (x) { return x.replace(/\s+/g, ' ').trim(); })
    .filter(function (x) { return x; }).slice(0, 30);
  if (!parts.length) return shopOut_();
  return shopLock_(function () {
    const sh = shopSheet_();
    const all = shopAll_();
    const cats = shopCats_(), alias = shopAliases_();
    shopWriteCatOrd_(sh, shopFill_(all, cats));
    cat = String(cat || '').trim();
    if (cat && cats.indexOf(cat) < 0) cat = '';
    const now = new Date().toISOString();
    const rows = [];
    const nextOrd = function (c) {
      let m = -1;
      all.forEach(function (x) { if (x.cat === c && x.ord !== null && x.ord > m) m = x.ord; });
      return m + 1;
    };
    parts.forEach(function (name) {
      const nk = shopNorm_(name);
      const dup = all.filter(function (x) { return shopNorm_(x.item) === nk; })[0];
      if (dup) {
        if (dup.done) {
          sh.getRange(dup.row, 3).setValue('0');
          sh.getRange(dup.row, 5).setValue(now);
          dup.done = false;
        }
        if (cat && dup.cat !== cat) {
          dup.cat = cat; dup.ord = nextOrd(cat);
          shopWriteCatOrd_(sh, [dup]);
          shopLearn_(dup.item, cat);
        }
        return;
      }
      const c = cat || shopGuess_(name, cats, alias);
      if (cat) shopLearn_(name, cat);
      const row = { id: 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), item: name, done: false, created: now, cat: c, ord: nextOrd(c), row: 0 };
      all.push(row);
      rows.push([row.id, name, '0', now, now, c, String(row.ord)]);
    });
    if (rows.length) {
      const start = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(start, 1, rows.length, SHOP_COLS.length).setNumberFormat('@').setValues(rows);
    }
    return shopOut_();
  });
}

function shopPageToggle(key, id, done) {
  shopAuth_(key);
  return shopLock_(function () {
    const it = shopAll_().filter(function (x) { return x.id === String(id); })[0];
    if (it) {
      const sh = shopSheet_();
      sh.getRange(it.row, 3).setValue(String(done) === '1' || String(done) === 'true' ? '1' : '0');
      sh.getRange(it.row, 5).setValue(new Date().toISOString());
    }
    return shopOut_();
  });
}

function shopPageDelete(key, id) {
  shopAuth_(key);
  return shopLock_(function () {
    const it = shopAll_().filter(function (x) { return x.id === String(id); })[0];
    if (it) shopSheet_().deleteRow(it.row);
    return shopOut_();
  });
}

// מוחק את כל מה שסומן כנקנה
function shopPageClear(key) {
  shopAuth_(key);
  return shopLock_(function () {
    const sh = shopSheet_();
    shopAll_().filter(function (x) { return x.done; }).sort(function (a, b) { return b.row - a.row; })
      .forEach(function (x) { sh.deleteRow(x.row); });
    return shopOut_();
  });
}

// סדר חדש אחרי גרירה בדף. cats = JSON של רשימת הקטגוריות כפי שהדף מציג,
// order = "id:מספר-קטגוריה,id:מספר-קטגוריה,..." לפי הסדר מלמעלה למטה. מוצר שעבר קטגוריה – נזכר לפעם הבאה.
function shopPageOrder(key, catsJson, order) {
  shopAuth_(key);
  let pc = [];
  try { pc = JSON.parse(catsJson || '[]'); } catch (e) { pc = []; }
  if (!Array.isArray(pc)) pc = [];
  return shopLock_(function () {
    const sh = shopSheet_();
    const all = shopAll_();
    let cats = shopCats_();
    const missing = pc.filter(function (c) { return c && cats.indexOf(String(c)) < 0; });
    if (missing.length) cats = shopSaveCats_(cats.slice(0, -1).concat(missing));
    const byId = {};
    all.forEach(function (x) { byId[x.id] = x; });
    const cnt = {}, changed = [];
    String(order || '').split(',').forEach(function (p) {
      const m = p.split(':'), x = byId[m[0]];
      if (!x) return;
      let c = String(pc[Number(m[1])] || '').trim();
      if (cats.indexOf(c) < 0) c = SHOP_GENERAL;
      cnt[c] = cnt[c] || 0;
      const o = cnt[c]++;
      if (x.cat !== c) { if (x.cat) shopLearn_(x.item, c); x.cat = c; x.ord = o; changed.push(x); }
      else if (x.ord !== o) { x.ord = o; changed.push(x); }
    });
    shopWriteCatOrd_(sh, changed);
    return shopOut_();
  });
}

// העברת מוצר אחד לקטגוריה (מהחלון "העבר לקטגוריה") – נכנס לסוף הקטגוריה
function shopPageSetCat(key, id, cat) {
  shopAuth_(key);
  return shopLock_(function () {
    const sh = shopSheet_();
    const all = shopAll_();
    let cats = shopCats_();
    cat = String(cat || '').replace(/\s+/g, ' ').trim().slice(0, 30);
    if (!cat) return shopOut_();
    if (cats.indexOf(cat) < 0) cats = shopSaveCats_(cats.slice(0, -1).concat([cat]));
    const x = all.filter(function (y) { return y.id === String(id); })[0];
    if (x && x.cat !== cat) {
      let m = -1;
      all.forEach(function (y) { if (y.cat === cat && y.ord !== null && y.ord > m) m = y.ord; });
      x.cat = cat; x.ord = m + 1;
      shopWriteCatOrd_(sh, [x]);
      shopLearn_(x.item, cat);
    }
    return shopOut_();
  });
}

// שמירת רשימת הקטגוריות מהחלון "סידור קטגוריות": cats = JSON של הרשימה החדשה (לפי הסדר),
// ren = JSON של שינויי שם {"שם ישן":"שם חדש"}. קטגוריה שנמחקה – המוצרים שלה עוברים ל"כללי".
function shopPageCats(key, catsJson, renJson) {
  shopAuth_(key);
  let nc = [], ren = {};
  try { nc = JSON.parse(catsJson || '[]'); } catch (e) { nc = []; }
  try { ren = JSON.parse(renJson || '{}') || {}; } catch (e) { ren = {}; }
  if (!Array.isArray(nc)) nc = [];
  return shopLock_(function () {
    const sh = shopSheet_();
    const old = shopCats_();
    const cats = shopSaveCats_(nc);
    const props = PropertiesService.getScriptProperties();
    const alias = shopAliases_();
    Object.keys(ren).forEach(function (o) {
      const n = String(ren[o] || '').replace(/\s+/g, ' ').trim().slice(0, 30);
      if (o && n && o !== n && cats.indexOf(n) >= 0) alias[o] = n;
    });
    old.forEach(function (o) { if (cats.indexOf(o) < 0 && !alias[o]) alias[o] = SHOP_GENERAL; });
    cats.forEach(function (c) { delete alias[c]; }); // שם שחזר לרשימה – משתמשים בו שוב ישירות
    props.setProperty('SHOP_CAT_ALIAS', JSON.stringify(alias));
    const all = shopAll_();
    // מוצרים מקטגוריה שנמחקה / שונה שמה: עוברים לקטגוריה החדשה, בסוף שלה
    const max = {}, changed = [];
    all.forEach(function (x) { if (x.cat && cats.indexOf(x.cat) >= 0 && x.ord !== null) max[x.cat] = Math.max(max[x.cat] === undefined ? -1 : max[x.cat], x.ord); });
    all.forEach(function (x) {
      if (!x.cat || cats.indexOf(x.cat) >= 0) return;
      const c = shopResolveCat_(x.cat, cats, alias);
      max[c] = (max[c] === undefined ? -1 : max[c]) + 1;
      x.cat = c; x.ord = max[c]; changed.push(x);
    });
    shopWriteCatOrd_(sh, changed);
    return shopOut_();
  });
}

// בדיקה ידנית מהעורך: מה המילון מנחש לכל מוצר שברשימה (לא משנה כלום)
function testShopGuess() {
  const cats = shopCats_(), alias = shopAliases_();
  shopAll_().forEach(function (x) { Logger.log(x.item + ' → ' + shopGuess_(x.item, cats, alias) + (x.cat ? '   (עכשיו: ' + x.cat + ')' : '')); });
}

// להרצה ידנית פעם אחת: מעביר לרשימה את משימות הקניות הפתוחות שהיו מפוזרות כמשימות
// (אישי, בלי תאריך, שמתחילות ב"קניות" / "לקנות" / "רשימת קניות" / "סקוטש") ומבטל אותן.
function migrateShoppingTasks() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let moved = 0, items = 0;
  try {
    tasksAll_().forEach(function (t) {
      if (['open', 'progress', 'postponed'].indexOf(t.status) < 0 || t.due || t.area !== 'אישי') return;
      const title = String(t.title || '').trim();
      if (!/^(קניות|לקנות|רשימת קניות|סקוטש)/.test(title)) return;
      const body = title.replace(/^(רשימת קניות|קניות|לקנות)\s*[:\-–]?\s*/, '');
      if (body) {
        const n = shopNorm_(body);
        if (n && n !== 'רשימת קניות') {
          const before = shopAll_().length;
          shopPageAdd(tasksKey_(), body);
          items += shopAll_().length - before;
        }
      }
      t.status = 'cancelled';
      t.note = (t.note ? t.note + '\n' : '') + 'הועבר לרשימת הקניות';
      t.updated = new Date().toISOString();
      taskWrite_(t);
      moved++;
    });
  } finally { lock.releaseLock(); }
  Logger.log('הועברו ' + moved + ' משימות, נוספו ' + items + ' מוצרים');
  return { moved: moved, items: items };
}

// ---------- יומן עדכונים לכל משימה (לשונית "עדכונים" באותו גיליון) ----------
// כל עדכון = טקסט חופשי + (לא חובה) תאריך ושעה של ההמשך. עדכון עם תאריך מזיז את
// תאריך המשימה ואת האירוע ביומן גוגל. ההערה הקיימת (note) נשארת כרקע של המשימה.
const UPD_SHEET_NAME = 'עדכונים';
const UPD_COLS = ['id', 'taskId', 'created', 'due', 'time', 'text'];

function updSheet_() {
  const ss = tasksSheet_().getParent();
  let sh = ss.getSheetByName(UPD_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(UPD_SHEET_NAME);
    sh.getRange(1, 1, sh.getMaxRows(), UPD_COLS.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, UPD_COLS.length).setValues([UPD_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}
function updStr_(v) { return v instanceof Date ? v.toISOString() : String(v === null || v === undefined ? '' : v); }
function updAll_() {
  const sh = updSheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, UPD_COLS.length).getValues().map(function (r, i) {
    return { id: updStr_(r[0]), taskId: updStr_(r[1]), created: updStr_(r[2]), due: dueStr_(r[3]),
             time: updStr_(r[4]), text: updStr_(r[5]), row: i + 2 };
  }).filter(function (u) { return u.id && u.taskId; });
}
// עדכונים לפי משימה (מהחדש לישן). ids – אובייקט {taskId: true} לסינון (אופציונלי)
function updByTask_(ids) {
  const out = {};
  updAll_().forEach(function (u) {
    if (ids && !ids[u.taskId]) return;
    (out[u.taskId] = out[u.taskId] || []).push({ id: u.id, at: u.created, due: u.due, time: u.time, text: u.text });
  });
  Object.keys(out).forEach(function (k) {
    out[k].sort(function (a, b) { return a.at < b.at ? 1 : a.at > b.at ? -1 : 0; });
  });
  return out;
}
function updLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// מוסיף עדכון למשימה. עם תאריך (ושעה) – מזיז את המשימה ואת האירוע ביומן להמשך הזה.
function tasksPageUpdateAdd(key, id, text, date, time) {
  if (key !== tasksKey_()) throw new Error('denied');
  text = String(text || '').replace(/\s+$/, '').slice(0, 500);
  date = String(date || '').trim(); time = String(time || '').trim();
  if (!text.trim()) throw new Error('empty text');
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('bad date');
  if (time && !/^\d{2}:\d{2}$/.test(time)) throw new Error('bad time');
  if (time && !date) date = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  return updLock_(function () {
    const t = tasksAll_().filter(function (x) { return x.id === id; })[0];
    if (!t) throw new Error('not found');
    const now = new Date().toISOString();
    const u = { id: 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), at: now,
                due: date, time: date ? time : '', text: text };
    const sh = updSheet_();
    const start = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(start, 1, 1, UPD_COLS.length).setNumberFormat('@')
      .setValues([[u.id, id, now, u.due, u.time, u.text]]);
    let err = '';
    if (date) {
      t.due = date; t.time = u.time;
      try { calendarWhen_(t); } catch (e) { console.log('calendar when failed', e); err = String(e.message || e); }
    }
    t.updated = now;
    taskWrite_(t);
    return { ok: true, update: u, due: t.due, time: t.time, ref: t.ref, error: err };
  });
}
// מוחק עדכון (למקרה של טעות). לא מחזיר את תאריך המשימה אחורה.
function tasksPageUpdateDelete(key, uid) {
  if (key !== tasksKey_()) throw new Error('denied');
  return updLock_(function () {
    const u = updAll_().filter(function (x) { return x.id === String(uid); })[0];
    if (u) updSheet_().deleteRow(u.row);
    return { ok: true };
  });
}

// ---------- דף הסימון (Web App: doGet) ----------
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.p === 'api') return tasksApi_(p); // לדף הקבוע ב-GitHub Pages
  if (p.p !== 'tasks' || p.k !== tasksKey_()) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">אין גישה.</p>');
  }
  const t = HtmlService.createTemplate(TASKS_PAGE_HTML);
  t.key = p.k;
  return t.evaluate()
    .setTitle('סגירת שבוע – משימות')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// נקרא מהדף (google.script.run) — בודק מפתח
function tasksPageData(key) {
  if (key !== tasksKey_()) throw new Error('denied');
  syncFromCalendar_();
  const ws = weekStart_(new Date()).toISOString();
  const items = tasksAll_().filter(function (t) {
    return ['open', 'progress', 'postponed'].indexOf(t.status) >= 0 || t.updated >= ws || t.created >= ws;
  });
  const ids = {};
  items.forEach(function (t) { ids[t.id] = true; });
  return { items: items, areas: TASK_AREAS, updates: updByTask_(ids) };
}
function tasksPageUpdate(key, id, status, note, area, title) {
  if (key !== tasksKey_()) throw new Error('denied');
  if (TASK_STATUSES.indexOf(status) < 0) throw new Error('bad status');
  const t = tasksAll_().filter(function (x) { return x.id === id; })[0];
  if (!t) throw new Error('not found');
  t.status = status;
  if (note !== undefined && note !== null) t.note = String(note).slice(0, 500);
  if (area && TASK_AREAS.indexOf(area) >= 0) t.area = area;
  if (title && String(title).trim()) t.title = String(title).trim().slice(0, 200);
  t.updated = new Date().toISOString();
  t.doneAt = status === 'done' ? (t.doneAt || t.updated) : '';
  taskWrite_(t);
  syncCalendar_(t);
  return { ok: true };
}
function tasksPageAdd(key, title, area, date, time) {
  if (key !== tasksKey_()) throw new Error('denied');
  const r = addTask_({ title: title, area: area, source: 'page' });
  if (r.task && !r.duplicate && date) tasksPageWhen(key, r.task.id, date, time);
  return r;
}

// תאריך + שעה מהדף → נשמר במשימה, והאירוע ביומן נוצר / זז בהתאם
function tasksPageWhen(key, id, date, time) {
  if (key !== tasksKey_()) throw new Error('denied');
  date = String(date || '').trim(); time = String(time || '').trim();
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('bad date');
  if (time && !/^\d{2}:\d{2}$/.test(time)) throw new Error('bad time');
  if (time && !date) date = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  const t = tasksAll_().filter(function (x) { return x.id === id; })[0];
  if (!t) throw new Error('not found');
  t.due = date; t.time = date ? time : '';
  t.updated = new Date().toISOString();
  if (date) {
    try { calendarWhen_(t); } catch (e) { console.log('calendar when failed', e); t.calError = String(e.message || e); }
  }
  taskWrite_(t);
  return { ok: true, ref: t.ref, error: t.calError };
}
function calendarWhen_(t) {
  const tz = 'Asia/Jerusalem';
  const ref = String(t.ref || '');
  let ev = null;
  if (ref.indexOf('cal:') === 0) {
    try { ev = Calendar.Events.get(TASKS_CALENDAR_ID, ref.slice(4)); } catch (e) { ev = null; }
    if (ev && ev.status === 'cancelled') ev = null;
  }
  let start, end;
  if (t.time) {
    let mins = 30; // משך ברירת מחדל, או המשך הקיים של האירוע
    if (ev && ev.start && ev.start.dateTime && ev.end && ev.end.dateTime) {
      mins = Math.max(5, Math.round((new Date(ev.end.dateTime) - new Date(ev.start.dateTime)) / 60000));
    }
    const off = Utilities.formatDate(new Date(t.due + 'T12:00:00Z'), tz, 'XXX');
    const s0 = new Date(t.due + 'T' + t.time + ':00' + off);
    const e0 = new Date(s0.getTime() + mins * 60000);
    start = { dateTime: Utilities.formatDate(s0, tz, "yyyy-MM-dd'T'HH:mm:ssXXX"), timeZone: tz };
    end = { dateTime: Utilities.formatDate(e0, tz, "yyyy-MM-dd'T'HH:mm:ssXXX"), timeZone: tz };
  } else { // בלי שעה → אירוע של יום שלם
    const n = new Date(t.due + 'T12:00:00Z'); n.setUTCDate(n.getUTCDate() + 1);
    start = { date: t.due };
    end = { date: Utilities.formatDate(n, 'UTC', 'yyyy-MM-dd') };
  }
  const prefix = t.status === 'done' ? '✅ ' : t.status === 'cancelled' ? '❌ ' : '';
  if (ev) {
    ev.start = start; ev.end = end; ev.summary = prefix + t.title;
    if (prefix) ev.reminders = { useDefault: false, overrides: [] };
    Calendar.Events.update(ev, TASKS_CALENDAR_ID, ev.id);
  } else {
    const made = Calendar.Events.insert({ summary: prefix + t.title, start: start, end: end,
      description: 'נוצר מדף המשימות' }, TASKS_CALENDAR_ID);
    t.ref = 'cal:' + made.id;
  }
}

// API לדף הקבוע (GET, JSON). כל קריאה חייבת את מפתח הדף.
function tasksApi_(p) {
  let out;
  try {
    if (p.k !== tasksKey_()) throw new Error('denied');
    if (p.a === 'list') out = tasksPageData(p.k);
    else if (p.a === 'update') out = tasksPageUpdate(p.k, p.id, p.status, p.note, p.area, p.title);
    else if (p.a === 'add') out = tasksPageAdd(p.k, p.title, p.area, p.date, p.time);
    else if (p.a === 'when') out = tasksPageWhen(p.k, p.id, p.date, p.time);
    else if (p.a === 'uadd') out = tasksPageUpdateAdd(p.k, p.id, p.text, p.date, p.time);
    else if (p.a === 'udel') out = tasksPageUpdateDelete(p.k, p.uid);
    else if (p.a === 'slist') out = shopPageList(p.k);
    else if (p.a === 'sadd') out = shopPageAdd(p.k, p.text, p.cat);
    else if (p.a === 'sorder') out = shopPageOrder(p.k, p.cats, p.order);
    else if (p.a === 'sset') out = shopPageSetCat(p.k, p.id, p.cat);
    else if (p.a === 'scats') out = shopPageCats(p.k, p.cats, p.ren);
    else if (p.a === 'stoggle') out = shopPageToggle(p.k, p.id, p.done);
    else if (p.a === 'sdel') out = shopPageDelete(p.k, p.id);
    else if (p.a === 'sclear') out = shopPageClear(p.k);
    else throw new Error('bad action');
  } catch (err) {
    out = { error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// משימה שנוצרה מהיומן → האירוע ביומן גוגל מתעדכן: שם, ובוצע ✅ / בוטל ❌ בתחילת השם
// (הבוט לא שולח תזכורת לאירוע שמסומן ✅ או ❌)
// דורש: שירותים (+) → Google Calendar API, והרצה אחת של authorizeCalendar
const TASKS_CALENDAR_ID = 'primary';
function syncCalendar_(t) {
  const ref = String(t.ref || '');
  if (ref.indexOf('cal:') !== 0) return;
  const prefix = t.status === 'done' ? '✅ ' : t.status === 'cancelled' ? '❌ ' : '';
  try {
    // בוצע / בוטל → בלי התראות; חזר לפתוח → התראות ברירת המחדל של היומן
    const closed = t.status === 'done' || t.status === 'cancelled';
    Calendar.Events.patch({
      summary: prefix + t.title,
      reminders: closed ? { useDefault: false, overrides: [] } : { useDefault: true },
    }, TASKS_CALENDAR_ID, ref.slice(4));
  } catch (e) {
    console.log('calendar sync failed', e);
  }
}
// היומן → המשימות: שינוי שם / תאריך / ✅ / ❌ / מחיקה ביומן מתעדכנים במשימות,
// ואירועים חדשים מתחילת השבוע ועד שנה קדימה נכנסים כמשימות. רץ לכל היותר פעם ב-2 דקות (בפתיחת הדף / שאלה לבוט).
function syncFromCalendar_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('calsync')) return;
  cache.put('calsync', '1', 120);
  try {
    const tz = 'Asia/Jerusalem';
    const byRef = {}; closePastCalendar_(todayYmd_());
    tasksAll_().forEach(function (t) { if (t.ref) byRef[t.ref] = t; });
    const ws = weekStart_(new Date());
    const events = calendarEvents_(ws, new Date(Date.now() + CAL_DAYS_AHEAD * 86400000));
    const fresh = [];
    events.forEach(function (ev) {
      const ref = 'cal:' + ev.id;
      const t = byRef[ref];
      let summary = String(ev.summary || '').trim();
      let st = ev.status === 'cancelled' ? 'cancelled' : null;
      if (/^✅/.test(summary)) { st = 'done'; summary = summary.replace(/^✅\s*/, ''); }
      else if (/^❌/.test(summary)) { st = 'cancelled'; summary = summary.replace(/^❌\s*/, ''); }
      const day = !ev.start ? '' : ev.start.date ? ev.start.date
        : Utilities.formatDate(new Date(ev.start.dateTime), tz, 'yyyy-MM-dd');
      const hm = ev.start && ev.start.dateTime
        ? Utilities.formatDate(new Date(ev.start.dateTime), tz, 'HH:mm') : '';
      if (t) {
        let changed = false;
        if (summary && summary !== t.title) { t.title = summary; changed = true; }
        if (day && day !== t.due) { t.due = day; changed = true; }
        if (day && hm !== String(t.time || '')) { t.time = hm; changed = true; }
        if (st && t.status !== st && t.status !== 'done') {
          t.status = st; t.doneAt = st === 'done' ? new Date().toISOString() : ''; changed = true;
        }
        if (!st && t.status === 'done' && day && day >= todayYmd_() && /\(נסגר אוטומטית:/.test(String(t.note || ''))) { t.status = 'open'; t.doneAt = ''; changed = true; } if (changed) { t.updated = new Date().toISOString(); taskWrite_(t); }
      } else if (summary && !st && !skipCalendarEvent_(ev, summary)) {
        fresh.push({ title: summary, due: day, time: hm, ref: ref });
      }
    });
    addCalendarTasks_(fresh);
  } catch (e) {
    console.log('calendar → tasks failed', e);
  }
}

// ---------- יומן עד שנה קדימה (23.12.2026) ----------
const CAL_DAYS_AHEAD = 366;
// כל האירועים בטווח, כולל עמודי המשך (nextPageToken)
function calendarEvents_(from, to) {
  let out = [], token = '';
  do {
    const q = {
      timeMin: from.toISOString(), timeMax: to.toISOString(), singleEvents: true, showDeleted: true, maxResults: 2500,
      fields: 'nextPageToken,items(id,status,summary,start,recurringEventId,recurrence,eventType)',
    };
    if (token) q.pageToken = token;
    const res = Calendar.Events.list(TASKS_CALENDAR_ID, q);
    out = out.concat(res.items || []);
    token = res.nextPageToken || '';
  } while (token);
  return out;
}
// מוסיף אירועי יומן חדשים כמשימות: קריאה אחת וכתיבה אחת לגיליון, בלי כפילויות.
function addCalendarTasks_(list) {
  if (!list.length) return 0;
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { console.log('calendar add: busy, next sync'); return 0; }
  try {
    const all = tasksAll_();
    const weekEnd = Utilities.formatDate(new Date(weekStart_(new Date()).getTime() + 7 * 86400000 + 43200000), 'Asia/Jerusalem', 'yyyy-MM-dd');
    const now = new Date().toISOString();
    const rows = [];
    list.forEach(function (p) {
      if (all.some(function (t) { return t.ref === p.ref; })) return;
      const title = String(p.title || '').slice(0, 200), nt = normTitle_(title);
      if (!title) return;
      const near = p.due < weekEnd;
      const same = !nt ? null : all.filter(function (t) {
        if (normTitle_(t.title) !== nt) return false;
        if (t.due === p.due) return true;                       // אותו שם ואותו יום – בכל סטטוס
        if (!isActive_(t)) return false;
        const ref = String(t.ref || '');
        if (ref.indexOf('call') === 0) return true;             // משימה משיחה עם אותו נוסח בדיוק
        return !ref && (!t.due || near);                        // משימה בלי קישור ליומן: בלי תאריך, או אירוע של השבוע
      })[0];
      if (same) {
        if (!same.ref && same.row) { // מחברים את המשימה הקיימת לאירוע
          same.ref = p.ref;
          same.due = p.due;
          if (p.time) same.time = p.time;
          same.updated = now;
          taskWrite_(same);
        }
        return;
      }
      const t = {
        id: 't' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), created: now, title: title, area: 'אחר',
        contact: '', phone: '', owner: '', due: p.due || todayIL_(), time: p.time || '', status: 'open', note: '',
        source: 'calendar', weeks: 0, updated: now, doneAt: '', ref: p.ref,
      };
      all.push(t);
      rows.push(TASK_COLS.map(function (c) { return t[c]; }));
    });
    if (rows.length) {
      const sh = tasksSheet_(), start = sh.getLastRow() + 1, missing = start + rows.length - 1 - sh.getMaxRows();
      if (missing > 0) sh.insertRowsAfter(sh.getMaxRows(), missing + 200);
      sh.getRange(start, 1, rows.length, TASK_COLS.length).setNumberFormat('@').setValues(rows);
    }
    return rows.length;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// אירועי יומן שלא נכנסים כמשימות חדשות (תיקון 17.12.2026): אירוע חוזר (אימון שבועי וכד'),
// אירוע שמסומן "אוטומטי" (למשל סריקה מתוזמנת), ימי הולדת / מיקום עבודה / מחוץ למשרד.
// אירוע שכבר מקושר למשימה ממשיך להתעדכן כרגיל.
function skipCalendarEvent_(ev, summary) {
  if (ev.recurringEventId || (ev.recurrence && ev.recurrence.length)) return true;
  if (/אוטומטי/.test(summary)) return true;
  if (ev.eventType && ev.eventType !== 'default' && ev.eventType !== 'fromGmail') return true;
  return false;
}

/* תיקון 20.12.2026: משימה מהיומן שהתאריך שלה עבר נסגרת לבד (רק סטטוס פתוח, היומן עצמו לא משתנה). אירוע רחוק מ-7 ימים לא נכנס לסיכומי הבוקר/ערב ולדוח השבועי; בדף ובשאלה לבוט הוא כן מוצג (23.12.2026). */ function todayYmd_() { return Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd'); } function closePastCalendar_(today) { const now = new Date().toISOString(); tasksAll_().forEach(function (t) { if (t.source !== 'calendar' || t.status !== 'open') return; const due = String(t.due || '').slice(0, 10); if (!due || due >= today) return; t.status = 'done'; t.doneAt = now; t.updated = now; t.note = (t.note ? t.note + '\n' : '') + '(נסגר אוטומטית: מועד האירוע ' + due.split('-').reverse().join('.') + ' עבר)'; taskWrite_(t); }); } function farCalendar_(t, today) { if (t.source !== 'calendar') return false; const due = String(t.due || '').slice(0, 10); return !!due && ymdDaysBetween_(today, due) > 7; } function authorizeCalendar() {
  Logger.log('יומן: ' + Calendar.Calendars.get(TASKS_CALENDAR_ID).summary);
}

// להרצה ידנית פעם אחת: יוצר את הגיליון והמפתח, ומדפיס את הקישור לדף
function setupTasks() {
  tasksSheet_();
  Logger.log('דף המשימות: ' + tasksPageUrl_());
  Logger.log('גיליון: ' + SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('TASKS_SHEET')).getUrl());
}

const TASKS_PAGE_HTML = `<!doctype html>
<html dir="rtl" lang="he"><head><meta charset="utf-8">
<style>
  :root{--bg:#f6f5f2;--card:#fff;--ink:#1f2328;--mute:#6b7075;--line:#e4e2dc;--ok:#1a7f4b;--warn:#b8860b;--bad:#b3261e;--acc:#2f5bd3}
  *{box-sizing:border-box} body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.45 system-ui,-apple-system,"Segoe UI",Arial,sans-serif}
  header{position:sticky;top:0;background:var(--bg);padding:14px 16px 8px;border-bottom:1px solid var(--line);z-index:2}
  h1{font-size:20px;margin:0 0 6px} .stats{display:flex;gap:8px;flex-wrap:wrap;font-size:13px;color:var(--mute)}
  .pill{background:var(--card);border:1px solid var(--line);border-radius:99px;padding:2px 10px}
  main{padding:8px 16px 90px;max-width:720px;margin:0 auto}
  h2{font-size:15px;margin:18px 0 6px;color:var(--mute)}
  .t{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:10px 12px;margin:8px 0}
  .t.done .ttl{text-decoration:line-through;color:var(--mute)}
  .row{display:flex;align-items:center;gap:10px}
  .row input[type=checkbox]{width:24px;height:24px;flex:none;accent-color:var(--ok)}
  .ttl{flex:1;font-weight:600;border-radius:6px;padding:2px 4px;outline:none}
  .ttl:focus{background:var(--bg);box-shadow:0 0 0 2px var(--acc)}
  .meta{font-size:12.5px;color:var(--mute);margin:4px 34px 0 0}
  .stuck{color:var(--bad);font-weight:600}
  .ctl{display:flex;gap:6px;margin:8px 34px 0 0;flex-wrap:wrap}
  select,textarea,input[type=text]{font:inherit;font-size:14px;border:1px solid var(--line);border-radius:8px;padding:6px 8px;background:#fff;color:var(--ink)}
  textarea{width:100%;min-height:36px;margin:6px 0 0}
  .btn{display:inline-block;text-decoration:none;font-size:13px;border:1px solid var(--line);border-radius:8px;padding:5px 10px;color:var(--ink);background:#fff}
  .saved{font-size:12px;color:var(--ok);margin-inline-start:6px}
  .add{display:flex;gap:6px;margin:12px 0} .add input{flex:1}
  @media (prefers-color-scheme:dark){:root{--bg:#16181b;--card:#1f2226;--ink:#e8e6e1;--mute:#9aa0a6;--line:#30343a}select,textarea,input[type=text],.btn{background:#26292e}}
</style></head><body>
<header><h1>סגירת שבוע – משימות</h1><div class="stats" id="stats">טוען…</div></header>
<main>
  <div class="add"><input type="text" id="newTitle" placeholder="משימה חדשה…"><select id="newArea"></select><button class="btn" onclick="addNew()">הוסף</button></div>
  <div id="list"></div>
</main>
<script>
const KEY = '<?!= key ?>';
const ST = {open:'פתוח',progress:'בתהליך',done:'בוצע',postponed:'נדחה',cancelled:'בוטל'};
let DATA = [], AREAS = [];
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}
function fmt(d){if(!d)return'';const x=new Date(d);return isNaN(x)?d:x.toLocaleDateString('he-IL',{day:'numeric',month:'numeric'})}
function tel(p){let d=String(p||'').replace(/\\D/g,'');if(d.startsWith('0'))d='972'+d.slice(1);return d}
function load(){google.script.run.withSuccessHandler(r=>{DATA=r.items;AREAS=r.areas;render()}).withFailureHandler(e=>{document.getElementById('stats').textContent='שגיאה: '+e.message}).tasksPageData(KEY)}
function render(){
  const c={done:0,progress:0,open:0,postponed:0,cancelled:0};DATA.forEach(t=>c[t.status]=(c[t.status]||0)+1);
  document.getElementById('stats').innerHTML=['<span class="pill">סה"כ '+DATA.length+'</span>','<span class="pill">✅ '+c.done+' בוצעו</span>','<span class="pill">🔄 '+c.progress+' בתהליך</span>','<span class="pill">⬜ '+c.open+' פתוחות</span>','<span class="pill">⏭ '+c.postponed+' נדחו</span>'].join('');
  document.getElementById('newArea').innerHTML=AREAS.map(a=>'<option>'+esc(a)+'</option>').join('');
  const waiting=DATA.filter(t=>t.owner&&t.status!=='done'&&t.status!=='cancelled');
  const mine=DATA.filter(t=>!waiting.includes(t));
  let h='';
  AREAS.forEach(a=>{const g=mine.filter(t=>(t.area||'אחר')===a);if(g.length)h+='<h2>'+esc(a)+'</h2>'+g.map(card).join('')});
  if(waiting.length)h+='<h2>⏳ מחכה לאחרים</h2>'+waiting.map(card).join('');
  document.getElementById('list').innerHTML=h||'<p>אין משימות השבוע 🙂</p>';
}
function card(t){
  const opts=Object.keys(ST).map(s=>'<option value="'+s+'"'+(s===t.status?' selected':'')+'>'+ST[s]+'</option>').join('');
  const m=[];
  if(t.owner)m.push('באחריות: '+esc(t.owner));
  if(t.contact)m.push('👤 '+esc(t.contact));
  if(t.due)m.push('עד: '+fmt(t.due));
  if(t.source&&t.source!=='daniel'&&t.source!=='page')m.push('נוסף ע"י הבוט');
  if(t.weeks>=2&&t.status!=='done')m.push('<span class="stuck">נדחה '+t.weeks+' שבועות</span>');
  let links='';
  if(t.phone){const d=tel(t.phone);links+='<a class="btn" target="_top" href="tel:+'+d+'">📞</a><a class="btn" target="_blank" href="https://wa.me/'+d+(t.owner?'?text='+encodeURIComponent('היי, רק מזכיר: '+t.title):'')+'">💬</a>'}
  return '<div class="t '+(t.status==='done'?'done':'')+'" id="t_'+t.id+'"><div class="row"><input type="checkbox" '+(t.status==='done'?'checked':'')+' onchange="setSt(\\''+t.id+'\\',this.checked?\\'done\\':\\'open\\')"><div class="ttl" contenteditable="true" title="לחיצה לעריכת השם" onblur="setTitle(\\''+t.id+'\\',this.innerText)">'+esc(t.title)+'</div></div>'+
   (m.length?'<div class="meta">'+m.join(' · ')+'</div>':'')+
   '<div class="ctl"><select onchange="setSt(\\''+t.id+'\\',this.value)">'+opts+'</select>'+'<select onchange="setArea(\\''+t.id+'\\',this.value)">'+AREAS.map(a=>'<option'+(a===(t.area||'אחר')?' selected':'')+'>'+esc(a)+'</option>').join('')+'</select>'+links+'<span class="saved" id="s_'+t.id+'"></span></div>'+
   '<div class="ctl" style="display:block"><textarea placeholder="הערה…" onchange="setNote(\\''+t.id+'\\',this.value)">'+esc(t.note)+'</textarea></div></div>';
}
function save(id,st,note,area,title){const s=document.getElementById('s_'+id);if(s)s.textContent='שומר…';google.script.run.withSuccessHandler(()=>{if(s)s.textContent='✓ נשמר'}).withFailureHandler(e=>{if(s)s.textContent='שגיאה'}).tasksPageUpdate(KEY,id,st,note,area||'',title||'')}
function setSt(id,st){const t=DATA.find(x=>x.id===id);t.status=st;save(id,st,t.note);render()}
function setTitle(id,v){const t=DATA.find(x=>x.id===id);v=String(v||'').replace(/\\s+/g,' ').trim();if(!v||v===t.title)return;t.title=v;save(id,t.status,t.note,'',v)}
function setArea(id,a){const t=DATA.find(x=>x.id===id);t.area=a;save(id,t.status,t.note,a);render()}
function setNote(id,v){const t=DATA.find(x=>x.id===id);t.note=v;save(id,t.status,v)}
function addNew(){const i=document.getElementById('newTitle');const v=i.value.trim();if(!v)return;const a=document.getElementById('newArea').value;google.script.run.withSuccessHandler(()=>{i.value='';load()}).tasksPageAdd(KEY,v,a)}
load();
</script></body></html>`;

function testTasks() {
  function t(p) { p.secret = SECRET; const o = JSON.parse(doPost({ postData: { contents: JSON.stringify(p) } }).getContent()); Logger.log(p.action + ' → ' + JSON.stringify(o).slice(0, 300)); }
  t({ action: 'addTask', title: 'בדיקת מערכת המשימות – אפשר לסמן בוצע', area: 'אישי', source: 'daniel' });
  t({ action: 'listTasks' });
  t({ action: 'weeklySummary' });
}