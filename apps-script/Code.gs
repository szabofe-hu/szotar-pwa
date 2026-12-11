/**
 * Szótár PWA – backend (Google Apps Script, a táblázathoz kötve)
 *
 * Script Properties (Projektbeállítások → Szkripttulajdonságok):
 *   ANTHROPIC_API_KEY  – az Anthropic API-kulcsod (sk-ant-...)
 *   APP_TOKEN          – tetszőleges hosszú jelszó; ugyanezt írod be a PWA beállításaiba
 *   MODEL              – (opcionális) alapértelmezés: claude-sonnet-5-5
 *
 * Telepítés: Telepítés → Új telepítés → Webalkalmazás,
 *   Végrehajtás mint: Én, Hozzáférés: Bárki. A kapott /exec URL kell a PWA-ba.
 */

var SHEET_NAME = 'Munkalap1';
var HEADERS = ['Dátum', 'Szó / Kifejezés', 'IPA', 'Fordítás / Definiálás', 'Szinonimák (Angol)', 'Használat', 'Etimológia'];

function doGet(e) {
  return handle_(e.parameter || {});
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  return handle_(body);
}

function handle_(req) {
  try {
    var props = PropertiesService.getScriptProperties();
    if (!req.token || req.token !== props.getProperty('APP_TOKEN')) {
      return json_({ ok: false, error: 'Hibás vagy hiányzó token.' });
    }
    var action = req.action || 'lookup';
    if (action === 'ping') return json_({ ok: true });
    if (action === 'list') {
      var page = listRows_(Number(req.offset) || 0, Math.min(Number(req.limit) || 20, 100), String(req.q || ''));
      return json_({ ok: true, rows: page.rows, total: page.total });
    }
    if (action === 'delete') return json_(deleteRow_(Number(req.row), String(req.word || '')));
    if (action === 'lookup') {
      var items = splitItems_(String(req.q || ''));
      if (!items.length) return json_({ ok: false, error: 'Üres keresés.' });
      if (items.length > 10) items = items.slice(0, 10);
      var results = items.map(function (it) { return lookupOne_(it, !!req.force, req.ety !== false && req.ety !== 'false'); });
      return json_({ ok: true, results: results });
    }
    return json_({ ok: false, error: 'Ismeretlen művelet.' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- táblázat ---------- */

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

function listRows_(offset, limit, q) {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return { rows: [], total: 0 };
  var vals = sh.getRange(2, 1, last - 1, 7).getDisplayValues();
  var key = norm_(q);
  var out = [];
  for (var i = vals.length - 1; i >= 0; i--) {
    var r = vals[i];
    if (key && norm_(r[1] + ' ' + r[3] + ' ' + r[4]).indexOf(key) === -1) continue;
    out.push({ idx: i + 2, r: r });
  }
  var rows = out.slice(offset, offset + limit).map(function (x) {
    var o = rowToObj_(x.r);
    o.row = x.idx;
    return o;
  });
  return { rows: rows, total: out.length };
}

function deleteRow_(row, word) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_();
    if (!(row >= 2 && row <= sh.getLastRow())) return { ok: false, error: 'A sor nem található, frissítsd a listát.' };
    var current = sh.getRange(row, 2).getDisplayValue();
    if (norm_(current) !== norm_(word)) return { ok: false, error: 'A sor időközben megváltozott, frissítsd a listát.' };
    sh.deleteRow(row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function rowToObj_(r) {
  return { date: r[0], word: r[1], ipa: r[2], translations: r[3], synonyms: r[4], usage: r[5], etymology: r[6] };
}

function findRow_(word) {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return null;
  var key = norm_(word);
  var vals = sh.getRange(2, 1, last - 1, 7).getDisplayValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (norm_(vals[i][1]) === key) return { index: i + 2, row: vals[i] };
  }
  return null;
}

function norm_(s) {
  return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim();
}

/* ---------- bemenet ---------- */

function splitItems_(q) {
  var seen = {}, out = [];
  q.split(/[\n,;]+/).forEach(function (raw) {
    var it = raw.replace(/^[\s"'“”‘’«»(\[]+|[\s"'“”‘’«»)\].,!?:]+$/g, '').trim();
    if (!it) return;
    var k = norm_(it);
    if (seen[k]) return;
    seen[k] = true;
    out.push(it);
  });
  return out;
}

/* ---------- szótár ---------- */

function lookupOne_(word, force, ety) {
  var hit = findRow_(word);
  if (hit && !force) {
    var o = rowToObj_(hit.row);
    o.cached = true;
    // Meglévő sor, de hiányzik az etimológia és most kérték: csak az üres cellákat pótoljuk
    if (ety && !String(hit.row[6] || '').trim()) {
      var add = askClaude_(word, true);
      var sh0 = sheet_();
      o.etymology = etymologyText_(add);
      sh0.getRange(hit.index, 7).setValue(o.etymology);
      if (!String(hit.row[5] || '').trim()) {
        o.usage = add.usage || '';
        sh0.getRange(hit.index, 6).setValue(o.usage);
      }
    }
    return o;
  }
  var entry = askClaude_(word, ety);
  var usage = entry.usage || '';
  if (!ety && entry.spelling_note) usage += (usage ? '\n' : '') + 'Helyesírás: ' + entry.spelling_note;
  var row = [
    Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd'),
    word,
    entry.ipa,
    numbered_(entry.translations),
    numbered_(entry.synonyms),
    usage,
    ety ? etymologyText_(entry) : ''
  ];
  var sh = sheet_();
  if (hit) sh.getRange(hit.index, 1, 1, 7).setValues([row]);
  else sh.appendRow(row);
  var res = rowToObj_(row);
  res.cached = false;
  return res;
}

/**
 * A modell néha tömb helyett szöveget ad egy tömb típusú mezőben (pl. JSON-szövegként
 * vagy soronként). Mindig tömböt ad vissza, hogy a .map ne dőljön el.
 */
function asList_(v) {
  if (Array.isArray(v)) return v;
  if (v == null || v === '') return [];
  if (typeof v === 'string') {
    var t = v.trim();
    if (/^[\[{]/.test(t)) {
      try { var parsed = JSON.parse(t); return Array.isArray(parsed) ? parsed : [parsed]; } catch (err) {}
    }
    return t.split(/\r?\n/).map(function (x) { return x.replace(/^\s*(?:[•\-*]|\d+\.)\s*/, '').trim(); }).filter(Boolean);
  }
  return [v];
}

function numbered_(list) {
  return asList_(list)
    .map(function (x, i) {
      if (typeof x === 'string') return (i + 1) + '. ' + x;
      return (i + 1) + '. ' + x.text + (x.cefr ? ' (' + x.cefr + ')' : '');
    })
    .join(';\n');
}

function etymologyText_(e) {
  var lines = asList_(e.etymology_components).map(function (c) { return '• ' + c; });
  if (e.etymology_development) lines.push(e.etymology_development);
  if (e.spelling_note) lines.push('Helyesírás: ' + e.spelling_note);
  return lines.join('\n');
}

var SYSTEM_PROMPT = [
  'Magyar nyelvű angol szótár vagy. Egy angol szóhoz vagy kifejezéshez szótári bejegyzést adsz, kizárólag a save_entry eszköz hívásával.',
  'Mezők:',
  '- ipa: brit (RP) átírás perjelek között, hangsúlyjellel, pl. /vəʊɡ/, /ɒn ðə spɒt/. Kifejezésnél az egész kifejezést írd át.',
  '- translations: 1–4 jelentés, a leggyakoribbal kezdve, gyakoriság szerint csökkenő sorrendben. Egy jelentés text mezője 1–3 vesszővel elválasztott magyar megfelelő vagy rövid magyar definíció (pl. "hirtelen ötlet, szeszély, kattanás"). Szófajonként eltérő jelentés külön elem. Kövesse a tétel nyelvtani alakját (kifejezésnél kifejezés, múlt idejű alaknál múlt idő). Pontosító megjegyzés zárójelben állhat.',
  '- synonyms: 2–5 angol szinonima vagy szinonim kifejezés, a jelentésben legközelebbivel kezdve, a tétel nyelvtani formáját követve.',
  '- cefr: A1, A2, B1, B2, C1 vagy C2. Jelentésnél az angol tétel adott jelentésének szintje (nem a magyar szóé), szinonimánál a szinonimáé. Forrás: English Vocabulary Profile (Cambridge) vagy Oxford 3000/5000, ha a szó vagy jelentés szerepel benne; jelentésenként eltérő szintet használd (pl. issue "ügy" B1, "lapszám" B2). Kifejezésnél a kifejezés saját besorolása, ennek hiányában a legritkább jelentéshordozó szó szintje. Ha egyik listában sem szerepel: C2.',
  '- usage: 1–2 rövid magyar mondat a gyakorlati használatról: stílus/regiszter és gyakoribb beszélt nyelvi megfelelő, melyik jelentés gyakoribb egy helyzetben, tipikus előfordulás, könnyen összetéveszthető alak. Ha a szó egyik szintlistában sem szerepel, ezt is jelezd egy félmondatban.',
  '- etymology_components: az összetétel vagy képzés elemei, egy-egy rövid magyar sorban: elem, forrásnyelv, eredeti alak, eredeti jelentés „idézőjelben”, és ha van, rokon szó (vö. ...). Egytövű szónál egyetlen sor a tő eredetéről. Ragozott alaknál a szótő etimológiája; kifejezésnél a jelentéshordozó szóé és, ha ismert, a kifejezés kialakulása.',
  '- etymology_development: 2–4 magyar mondat arról, hogyan jutott a szó az eredeti jelentéstől a maiig.',
  '- spelling_note: csak ha a tétel helyesírása gyanús vagy nem angol szó; ilyenkor javasold a helyes alakot. Egyébként üres.',
  'Ne találj ki etimológiát. Ha az eredet bizonytalan vagy vitatott, írd ki, hogy „bizonytalan eredetű”, és a valószínű magyarázatot jelöld annak. Ha nem vagy biztos egy részletben, hagyd ki. Pontos évszámot csak biztos tudás esetén adj; korszakot (óangol, középangol, kora újkor) használhatsz.'
].join('\n');

var LEVEL = { type: 'string', enum: ['A1', 'A2', 'B1', 'B2', 'C1', 'C2'] };
var ITEM = { type: 'object', properties: { text: { type: 'string' }, cefr: LEVEL }, required: ['text', 'cefr'] };
function entryTool_(ety) {
  var props = {
    ipa: { type: 'string' },
    translations: { type: 'array', items: ITEM },
    synonyms: { type: 'array', items: ITEM },
    usage: { type: 'string' },
    spelling_note: { type: 'string' }
  };
  var required = ['ipa', 'translations', 'synonyms', 'usage'];
  if (ety) {
    props.etymology_components = { type: 'array', items: { type: 'string' } };
    props.etymology_development = { type: 'string' };
    required.push('etymology_components', 'etymology_development');
  }
  return {
    name: 'save_entry',
    description: 'Szótári bejegyzés mentése.',
    input_schema: { type: 'object', properties: props, required: required }
  };
}

function askClaude_(word, ety) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('Hiányzik az ANTHROPIC_API_KEY a szkripttulajdonságokból.');
  var payload = {
    model: props.getProperty('MODEL') || 'claude-sonnet-5-5',
    max_tokens: 4000,
    system: SYSTEM_PROMPT,
    tools: [entryTool_(ety)],
    tool_choice: { type: 'auto' },
    messages: [{ role: 'user', content: 'Tétel: ' + word + (ety ? '' : '\nEtimológia most nem kell: az etymology_* mezőket hagyd ki.') + '\nHívd meg a save_entry eszközt a bejegyzéssel.' }]
  };
  var resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = resp.getResponseCode();
  var data = JSON.parse(resp.getContentText());
  if (code !== 200) throw new Error('Anthropic API hiba (' + code + '): ' + (data.error && data.error.message || ''));
  var text = '';
  for (var i = 0; i < data.content.length; i++) {
    var c = data.content[i];
    if (c.type === 'tool_use' && c.name === 'save_entry') return c.input;
    if (c.type === 'text') text += c.text;
  }
  // Tartalék: ha a modell eszközhívás helyett JSON-t írt szövegként
  var m = text.match(/\{[\s\S]*\}/);
  if (m) { try { var o = JSON.parse(m[0]); if (o.ipa && o.translations) return o; } catch (err) {} }
  throw new Error('A modell nem adott bejegyzést.');
}

/** Kézi teszt az Apps Script szerkesztőből: futtasd, és nézd a naplót. */
function teszt() {
  Logger.log(JSON.stringify(lookupOne_('forestalled', true, true), null, 2));
}
