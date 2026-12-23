// TypeRush 2.0 backend. Paste into Extensions > Apps Script of a Google Sheet.
const MODE = "";      // e.g. "time 60" to allow only that test
const ATTEMPTS = 0;   // tests per person, 0 = unlimited
const MODES = ["time 15", "time 30", "time 60", "time 120", "words 10", "words 25", "words 50", "words 100"];
const rand = n => Math.floor(Math.random() * n);
const pick = a => a[rand(a.length)];
const better = (a, b) => b.wpm - a.wpm || b.accuracy - a.accuracy || a.at - b.at;
const WORDS = "time year people way day man thing woman life child world school state family student group country problem hand part place case week company system program question work government number night point home water room mother area money story fact month lot right study book eye job word business issue side kind head house service friend father power hour game line end member law car city community name president team minute idea body information back parent face others level office door health person art war history party result change morning reason research girl guy moment air teacher force education code data logic network server stack queue array loop function value input output binary cloud kernel debug compile".split(" ");

function makeWords(n, punct, nums) {
  let cap = true;
  return Array.from({ length: n }, (_, i) => {
    let w = nums && rand(10) === 0 ? String((1 + rand(9999))) : pick(WORDS);
    if (!punct) return w;
    if (cap) w = w[0].toUpperCase() + w.slice(1);
    cap = false;
    const r = rand(100);
    if (i === n - 1 || r < 10) { cap = true; return w + pick([".", ".", "?", "!"]); }
    if (r < 18) return w + ",";
    if (r < 21) return `"${w}"`;
    if (r < 23) return `(${w})`;
    return w;
  });
}

// Monkeytype scoring: only fully correct words (and their spaces) count towards WPM
function score(words, typed, mins, timed) {
  const got = typed.split(" ").slice(0, words.length);
  let good = 0, all = 0;
  const chars = [0, 0, 0, 0]; // correct, incorrect, extra, missed
  got.forEach((g, i) => {
    const w = words[i], last = i === got.length - 1;
    for (let j = 0; j < g.length; j++) chars[j >= w.length ? 2 : g[j] === w[j] ? 0 : 1]++;
    if (!(last && timed)) chars[3] += Math.max(0, w.length - g.length);
    all += g.length + (last ? 0 : 1);
    if (g === w) good += g.length + (last ? 0 : 1);
    else if (last && timed && w.startsWith(g)) good += g.length;
  });
  return { wpm: +(good / 5 / mins).toFixed(2), raw: +(all / 5 / mins).toFixed(2), chars: chars.join("/") };
}

function consistency(samples) {
  const a = (Array.isArray(samples) ? samples : []).slice(0, 600).map(Number).filter(n => n >= 0);
  const mean = a.reduce((s, n) => s + n, 0) / a.length;
  if (!mean) return 0;
  const c = Math.sqrt(a.reduce((s, n) => s + (n - mean) ** 2, 0) / a.length) / mean;
  return Math.round(100 * (1 - Math.tanh(c + c ** 3 / 3 + c ** 5 / 5)));
}


function sheet(name, header) {
  const book = SpreadsheetApp.getActive();
  let sh = book.getSheetByName(name);
  if (!sh) { sh = book.insertSheet(name); sh.appendRow(header); }
  return sh;
}
const players = () => sheet("Players", ["name", "token", "used"]);
const results = () => sheet("Results", ["name", "mode", "wpm", "raw", "accuracy", "consistency", "chars", "at"]);
const reply = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function locked(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const out = fn(); SpreadsheetApp.flush(); return out; } finally { lock.releaseLock(); }
}

function bests(mode) {
  const best = {};
  results().getDataRange().getValues().slice(1).forEach(([name, m, wpm, raw, accuracy, consistency, chars, at]) => {
    if (m !== mode) return;
    const r = { name, wpm, raw, accuracy, consistency, at: new Date(at).getTime() }, k = String(name).toLowerCase();
    if (!best[k] || better(r, best[k]) < 0) best[k] = r;
  });
  return Object.values(best).sort(better);
}

function doGet(e) {
  const mode = String(e.parameter.mode || ""), cache = CacheService.getScriptCache();
  let out = cache.get("board " + mode);
  if (!out) { out = JSON.stringify(bests(mode).slice(0, 100)); cache.put("board " + mode, out, 5); }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try { return reply(handle(JSON.parse(e.postData.contents))); }
  catch (err) { console.error(err); return reply({ error: "Server is busy. Try again." }); }
}

function handle(b) {
  const cache = CacheService.getScriptCache();
  const rows = () => players().getDataRange().getValues();
  if (b.action === "login") return locked(() => {
    const name = String(b.name || "").trim().replace(/\s+/g, " ");
    if (!/^\p{L}[\p{L}\p{M}.' -]{2,49}$/u.test(name) || !name.includes(" "))
      return { error: "Enter your full name (first name and surname or initial)." };
    let p = rows().slice(1).find(r => String(r[0]).toLowerCase() === name.toLowerCase());
    if (p && p[1] !== b.token) return { error: "That name is already registered. If it is yours, ask an organiser to reset it." };
    if (!p) { p = [name, Utilities.getUuid(), 0]; players().appendRow(p); }
    return { name: p[0], token: p[1], lock: MODE };
  });

  const all = rows(), i = all.findIndex((r, n) => n && r[1] === b.token);
  if (i < 0) return { error: "Please log in again." };
  const name = all[i][0], used = Number(all[i][2]), runKey = "run " + b.token;
  const left = u => ATTEMPTS ? Math.max(0, ATTEMPTS - u) : null;

  if (b.action === "start") {
    if (ATTEMPTS && used >= ATTEMPTS) return { error: "You have used all your attempts." };
    const mode = MODE || b.mode, punct = !MODE && b.punct, nums = !MODE && b.nums;
    if (!MODES.includes(mode)) return { error: "Unknown test mode." };
    const [type, n] = mode.split(" ");
    const run = { type, n: +n, key: mode + (punct ? " punctuation" : "") + (nums ? " numbers" : ""),
      words: makeWords(type === "words" ? +n : +n * 5, punct, nums), began: 0 };
    cache.put(runKey, JSON.stringify(run), 3600);
    return { words: run.words, type, n: run.n, key: run.key, left: left(used) };
  }

  const r = JSON.parse(cache.get(runKey) || "null");
  if (!r) return { error: "Start a new test." };
  if (b.action === "go") return locked(() => {
    const u = Number(players().getRange(i + 1, 3).getValue());
    if (r.began || (ATTEMPTS && u >= ATTEMPTS)) return { error: "Start a new test." };
    r.began = Date.now();
    cache.put(runKey, JSON.stringify(r), 3600);
    players().getRange(i + 1, 3).setValue(u + 1);
    return {};
  });
  if (b.action === "finish") return locked(() => {
    if (!cache.get(runKey) || !r.began) return { error: "Start a new test." };
    cache.remove(runKey);
    const real = Date.now() - r.began, timed = r.type === "time", ms = timed ? r.n * 1000 : Number(b.ms);
    // Apps Script requests can lag by several seconds, so the margin is wide
    if (!(ms > 500 && real > ms - 8000 && real < ms + 30000)) return { error: "Result not accepted: timing was off." };
    const typed = String(b.typed || ""), s = score(r.words, typed, ms / 60000, timed);
    const hits = Math.max(0, +b.hits || 0), misses = Math.max(0, +b.misses || 0);
    s.accuracy = hits + misses ? +(hits / (hits + misses) * 100).toFixed(2) : 0;
    s.consistency = consistency(b.samples);
    if (s.wpm > 300 || hits < typed.length * 0.8) return { error: "Result not accepted." };
    const old = bests(r.key).find(x => x.name === name);
    s.at = Date.now();
    results().appendRow([name, r.key, s.wpm, s.raw, s.accuracy, s.consistency, "'" + s.chars, new Date(s.at)]);
    cache.remove("board " + r.key);
    return { ...s, pb: !old || better(s, old) < 0, left: left(used) };
  });
  return { error: "Unknown request." };
}
