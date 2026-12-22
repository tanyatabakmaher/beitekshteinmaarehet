/**
 * קורא את לוח הגאנט (קובץ xlsx בגוגל דרייב) ישירות מהדפדפן ומחזיר רשימת אירועים.
 * הקובץ חייב להיות משותף לכל מי שיש לו קישור (צפייה מספיקה).
 */
const FILE_ID = '1qPLdAFbH7BJun532jFCaNNl-kAagYJd1';
const START_YEAR = 2026; // השנה שבה מתחיל ספטמבר

// תא שמכיל אחת מהמילים האלה לא יופיע באתר
const HIDE = /פנימי|מתחתנ|הגשת תעודות/;

async function readSheet() {
  const r = await fetch('https://docs.google.com/spreadsheets/d/' + FILE_ID + '/export?format=xlsx', { credentials: 'omit', cache: 'no-store', signal: AbortSignal.timeout(30000) });
  if (!r.ok) throw new Error('HTTP ' + r.status);
  const buf = await r.arrayBuffer();
  const [sheet, strings] = await Promise.all([unzip(buf, 'xl/worksheets/sheet1.xml'), unzip(buf, 'xl/sharedStrings.xml')]);
  const events = parseSheet(sheet, strings);
  if (!events.some(e => e[1] !== 'h')) throw new Error('no events'); // מבנה לא מוכר: עדיף העותק הקודם
  return { updated: new Date().toISOString(), events };
}

// מחלץ קובץ אחד מתוך ה-xlsx (שהוא קובץ zip)
async function unzip(buf, name) {
  const v = new DataView(buf), td = new TextDecoder();
  let e = buf.byteLength - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('not a zip');
  let p = v.getUint32(e + 16, true);
  for (let n = v.getUint16(e + 10, true); n--;) {
    const len = v.getUint16(p + 28, true);
    if (td.decode(new Uint8Array(buf, p + 46, len)) === name) {
      const at = v.getUint32(p + 42, true), start = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true);
      const data = new Blob([new Uint8Array(buf, start, v.getUint32(p + 20, true))]);
      return v.getUint16(p + 10, true) ? new Response(data.stream().pipeThrough(new DecompressionStream('deflate-raw'))).text() : data.text();
    }
    p += 46 + len + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  throw new Error('missing ' + name);
}

// ---------- פענוח ----------
const GRADES = ['ז', 'ח', 'ט', 'י', 'יא', 'יב'];
const MONTHS = { 'ספטמבר': 9, 'אוקטובר': 10, 'נובמבר': 11, 'דצמבר': 12, 'ינואר': 1, 'פברואר': 2, 'מרץ': 3, 'אפריל': 4, 'מאי': 5, 'יוני': 6, 'יולי': 7, 'אוגוסט': 8 };
// [זיהוי, שם לתצוגה, יום חופש]
const HOLIDAYS = [
  [/ערב ראש השנה/, 'ערב ראש השנה', 1], [/ראש השנה/, 'ראש השנה', 1], [/גדליה/, 'צום גדליה'], [/ערב יום כיפור/, 'ערב יום כיפור', 1], [/יום כיפור/, 'יום כיפור', 1],
  [/ערב סוכות/, 'ערב סוכות', 1], [/חופשת סוכות/, 'חופשת סוכות', 1], [/סוכות/, 'סוכות', 1], [/שמחת תורה/, 'שמחת תורה', 1], [/רבין/, 'יום הזיכרון ליצחק רבין'], [/סיגד/, 'חג הסיגד'],
  [/חנוכה/, 'חנוכה', 1], [/בטבת/, 'עשרה בטבת'], [/בשבט/, 'ט״ו בשבט'], [/תענית אסתר/, 'תענית אסתר'], [/שושן פורים/, 'שושן פורים', 1], [/פורים/, 'פורים', 1],
  [/ערב פסח/, 'ערב פסח', 1], [/שביעי של פסח/, 'שביעי של פסח', 1], [/פסח/, 'פסח', 1], [/יום השואה/, 'יום השואה'], [/יום הזי?כרון/, 'יום הזיכרון'], [/העצמאות/, 'יום העצמאות', 1],
  [/בעומר/, 'ל״ג בעומר', 1], [/יום ירושלים/, 'יום ירושלים'], [/ערב שבועות/, 'ערב שבועות', 1], [/שבועות/, 'שבועות', 1], [/בתמוז/, 'י״ז בתמוז'], [/באב/, 'ט׳ באב'],
  [/יום המשפחה/, 'יום המשפחה'], [/בחירות לכנסת/, 'יום בחירות לכנסת'], [/^חופש/, 'חופש', 1]
];
const SUBJECTS = [[/תנ[״"]?ך/, 'תנ״ך'], [/מתמטיקה/, 'מתמטיקה'], [/ספרות/, 'ספרות'], [/אזרחות/, 'אזרחות'], [/היסטוריה/, 'היסטוריה'], [/אנגלית/, 'אנגלית'], [/חקלאות/, 'חקלאות'], [/לשון/, 'לשון'], [/תקשורת( מקדמת)?/, 'תקשורת מקדמת']];
// ניסוחים מיוחדים: הטקסט בגיליון -> [סוג, שם, כיתות (ריק = לפי השורה), הערה]
const SPECIAL = {
  'מבצע דוגו אתי מיניות י+יב': [['p', 'מבצע דוגו'], ['p', 'מיניות עם אתי', 'י יב']],
  'אתי מיניות י+יב': [['p', 'מיניות עם אתי', 'י יב']],
  'תחרות אתלטיקה אתי מיניות': [['p', 'תחרות אתלטיקה'], ['p', 'מיניות עם אתי']],
  'בגרות אנגלית חלוקת תעודות': [['m', 'בגרות באנגלית'], ['p', 'חלוקת תעודות']],
  'הפנינג פתיחת שנה החל מ11': [['p', 'הפנינג פתיחת שנה', '', 'החל מ־11']],
  'פעילות מועצת תלמידים 10-13': [['p', 'פעילות מועצת תלמידים', '', '10:00-13:00']],
  'סדנא להתסכל כשקשה לא לתאם כלום': [['p', 'סדנה: להסתכל כשקשה', '', 'לא לתאם כלום ביום הזה']],
  'כנס נוער מתקן עולם קבוצת יזמות': [['p', 'כנס נוער מתקן עולם', '', 'קבוצת יזמות']],
  'הרצאה מעיבירי הלפיד': [['p', 'הרצאה מעבירי הלפיד']],
  'פעילו. חושן 4+5': [['p', 'פעילות חושן 4+5']],
  'יא2 מעורבות יובלים חטב': [['p', 'מעורבות, יובלים חט״ב', 'יא2']],
  'י1+2 מעורבות בסביוים': [['p', 'מעורבות בסביונים', 'י1 י2']],
  'סיור ספרות בית ביאליק': [['p', 'סיור ספרות, בית ביאליק']],
  'זום הורים תכלס': [['p', 'זום הורים תכל׳ס']],
  'שבוע חנג': [['p', 'שבוע חנ״ג', '', 'מתחיל היום']],
  'לשןן': [['p', 'לשון']]
};

function parseSheet(sheetXml, stringsXml) {
  const dec = s => s.replace(/&#(\d+);/g, (_, n) => String.fromCharCode(n)).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const texts = x => dec([...x.matchAll(/<t(?: [^>]*)?>([^<]*)<\/t>/g)].map(m => m[1]).join('')).replace(/[\s\u200e\u200f]+/g, ' ').trim();
  const strings = [...stringsXml.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => texts(m[1] || ''));
  const rows = {};
  for (const m of sheetXml.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    if (!m[4]) continue;
    const v = (m[4].match(/<v>([^<]*)<\/v>/) || [])[1];
    const text = /t="s"/.test(m[3]) ? strings[+v] : /t="inlineStr"/.test(m[3]) ? texts(m[4]) : dec(v || '').trim();
    if (!text) continue;
    const col = [...m[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
    (rows[m[2]] = rows[m[2]] || {})[col] = text;
  }

  const iso = (y, mo, d) => new Date(Date.UTC(y, mo - 1, d)).toISOString().slice(0, 10);
  const yearOf = mo => mo >= 9 ? START_YEAR : START_YEAR + 1;
  const out = [], seen = {};
  const add = (d, t, n, c, x, off) => {
    const key = [d, n, c].join('|');
    if (seen[key]) return;
    seen[key] = 1;
    out.push([d, t, n, c, x || '', off ? 1 : 0]);
  };
  // חופשת סוכות מסומנת בגיליון כציור ולא כתא
  [27, 28, 29, 30].forEach(d => add(iso(START_YEAR, 9, d), 'h', 'חופשת סוכות', 'כללי', '', 1));
  [1, 2].forEach(d => add(iso(START_YEAR, 10, d), 'h', 'חופשת סוכות', 'כללי', '', 1));

  let week = null; // תאריך יום ראשון של השבוע הנוכחי
  let grade = 'כללי';
  Object.keys(rows).map(Number).sort((a, b) => a - b).forEach(r => {
    const row = rows[r], label = row[1];
    if (label === 'תאריך') { week = null; return; }
    if (MONTHS[label]) { // פס החודש: עמודה B היא ה-1 לחודש
      Object.keys(row).filter(c => c > 1 && c <= 32).forEach(c => {
        const h = HOLIDAYS.find(h => h[0].test(row[c]));
        const date = iso(yearOf(MONTHS[label]), MONTHS[label], c - 1);
        if (h) add(date, 'h', h[1], 'כללי', /בעומר/.test(row[c]) ? 'חופש בחטיבה ובתיכון' : '', h[2]);
        else if (/^פתיחת שנה/.test(row[c])) add(date, 'p', 'פתיחת שנת הלימודים', 'כללי');
      });
      week = null;
      return;
    }
    const cells = Object.keys(row).map(Number).filter(c => c > 1 && c < 30);
    if (!label || !GRADES.concat('כללי').includes(label)) {
      // שורת תאריכים: רוב הקולות קובע את יום ראשון, כך שתא חסר או שגוי לא מזיק
      const votes = {};
      cells.forEach(c => {
        const m = row[c].match(/^\.?(\d{1,2})\.(\d{1,2})$/);
        if (!m || +m[2] < 1 || +m[2] > 12) return;
        const k = iso(yearOf(+m[2]), +m[2], +m[1] - Math.floor((c - 2) / 4));
        if (new Date(k).getUTCDay() === 0) votes[k] = (votes[k] || 0) + 1;
      });
      const best = Object.keys(votes).sort((a, b) => votes[b] - votes[a])[0];
      if (best) { week = best; grade = 'כללי'; return; }
      if (cells.some(c => row[c].length === 1)) return; // שורת כותרות א-ש
    }
    if (label) grade = label;
    if (!week) return;
    cells.forEach(c => {
      if (row[c].length < 2) return;
      const s = week.split('-').map(Number);
      parseCell(row[c], grade).forEach(e => add(iso(s[0], s[1], s[2] + Math.floor((c - 2) / 4)), ...e));
    });
  });
  // יום חסר באמצע חופשה (למשל שבת) מושלם, ושביעי של פסח לא מוכפל
  out.filter(e => e[5]).forEach(e => {
    const p = e[0].split('-').map(Number), gap = iso(p[0], p[1], p[2] + 1), after = iso(p[0], p[1], p[2] + 2);
    if (seen[[after, e[2], e[3]].join('|')]) add(gap, 'h', e[2], e[3], '', 1);
  });
  const last = out.filter(e => e[2] === 'שביעי של פסח').map(e => e[0]);
  return out.filter(e => !(e[2] === 'פסח' && last.includes(e[0]))).sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0);
}

function parseCell(raw, grade) {
  if (HIDE.test(raw)) return [];
  if (SPECIAL[raw]) return SPECIAL[raw].map(e => [e[0], e[1], e[2] || grade, e[3]]);
  const exam = /מבחן|בגרות|^אנגלית/.test(raw);
  if (!exam && grade === 'כללי') {
    const h = HOLIDAYS.find(h => h[0].test(raw));
    if (h) return [['h', h[1], 'כללי', '', h[2]]];
  }

  // כיתות שמוזכרות בטקסט גוברות על השורה
  const found = [];
  let note = '';
  let text = raw.replace(/([א-ת])[׳'](?=[\s\d+)]|$)/g, '$1')
    .replace(/(?<![א-ת״"])(?:(יא)(?:[ -]*([12](?:\+[12])*)(?![\d-]))?|(יב)|(י)(?:[ -]*([123](?:\+[123])*)(?![\d-]))?|(ט|ח|ז)(?:[ -]*([1-4])))(?![א-ת״"\d])/g, (m, a, an, b, y, yn, o, on) => {
      const g = a || b || y || o, nums = (an || yn || on || '').split('+').filter(Boolean);
      const uniq = [...new Set(nums)];
      if (uniq.length < nums.length) { found.push(g); note = 'בלוח המקורי כתוב: ' + m.trim(); }
      else if (!uniq.length || uniq.length === { 'יא': 2, 'י': 3 }[g]) found.push(g);
      else uniq.forEach(n => found.push(g + n));
      return ' ';
    });
  const who = [...new Set(found)].join(' ') || grade;

  if (exam) {
    const paren = (text.match(/\(([^)]*\d[^)]*)\)/) || [])[1];
    if (paren) { note = paren; text = text.replace(/\([^)]*\)/, ' '); }
    const subj = SUBJECTS.map(s => [text.search(s[0]), s[1]]).filter(s => s[0] >= 0).sort((a, b) => a[0] - b[0])[0];
    let name = subj ? subj[1] : tidy(text.replace(/מבחן( ב(?=[א-ת]))?/, ''));
    if (/בגרות/.test(text)) name = subj ? 'בגרות ב' + subj[1] : name;
    if (/4\s*-?\s*5/.test(text)) name += ' 4-5 יח״ל';
    else { const u = text.match(/(?:^|\s)([345])\s*יח/); if (u) name += ' ' + u[1] + ' יח״ל'; }
    if (/שכבתי/.test(text)) name += ' (שכבתי)';
    if (/מגמה/.test(text)) name += ' (מגמה)';
    if (/מטלת/.test(text)) name += ' (מטלת מבחן)';
    return [['m', name || 'מבחן', who, note]];
  }
  // פעילות: שמות פרטיים בסוגריים או ברשימה "א+ב+ג -" לא יוצאים לאתר
  text = text.replace(/\((?![^)]*\d)[^)]*\)/g, ' ').replace(/^\s*[א-ת]+(?:\s*\+\s*[א-ת]+)+\s*-\s*/, '');
  return [['p', tidy(text) || 'פעילות', who, note]];
}

function tidy(s) {
  return s.replace(/\s+/g, ' ').replace(/^[\s+\-,]+|[\s+\-,]+$/g, '').replace(/כדורגל בי"ס/, 'כדורגל');
}
