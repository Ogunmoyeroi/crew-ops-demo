/* ============================== Dates ============================== */

function tz_() { return Session.getScriptTimeZone(); }
function dateKey_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function addDays_(d, n) { const x = new Date(d.getTime()); x.setDate(x.getDate() + n); return x; }
function keyToDate_(k) { const p = k.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function niceDate_(k) { return Utilities.formatDate(keyToDate_(k), tz_(), 'EEE M/d'); }

function findDayHeader_(row, today) {
  for (let i = 0; i < row.length; i++) {
    const text = String(row[i]);
    const m = text.match(DAY_RE);
    if (!m) continue;
    const month = Number(m[2]);
    const day = Number(m[3]);
    let year;
    if (m[4]) {
      year = Number(m[4]);
      if (year < 100) year += 2000;
    } else {
      // No year on the header: pick the year that puts the date closest to today.
      const y = today.getFullYear();
      let best = null;
      [y - 1, y, y + 1].forEach(function (yy) {
        const diff = Math.abs(new Date(yy, month - 1, day, 12).getTime() - today.getTime());
        if (!best || diff < best.diff) best = { yy: yy, diff: diff };
      });
      year = best.yy;
    }
    const d = new Date(year, month - 1, day, 12);
    if (d.getMonth() !== month - 1) return null;
    return { key: dateKey_(d), label: text.trim() };
  }
  return null;
}

/* ============================== Schedule parsing ============================== */

const SCHEDULE_MEMO = {};

/**
 * Reads the schedule tab into { 'yyyy-MM-dd': { key, label, vehicles: [...], unlinked: [...] } }.
 * Day block   = a row whose cell reads like "Tuesday 10/27" (any color).
 * Vehicle row = a row whose column B says "Paid" (truck / cart header).
 * Job row     = a row under a vehicle header with a Goodshuffle contract # in column M.
 * Stop row    = a row under a vehicle header with a name but no contract (a subrent pickup or return, a vendor run):
 *               shown to the crew with its details and Arrived / Leaving, no job report.
 */
function readSchedule_(fromKey, toKey) {
  toKey = toKey || fromKey;
  const memoKey = (fromKey || '*') + '~' + (toKey || '*');
  if (SCHEDULE_MEMO[memoKey]) return SCHEDULE_MEMO[memoKey];
  const today = new Date();
  const out = {};
  scheduleTabs_().forEach(function (t) {
    const H = scheduleHeads_(t);
    if (H.heads.length && fromKey && (H.last < fromKey || H.first > toKey)) return; // nothing in this tab for these days
    let start = 1, end = H.lastRow;
    if (fromKey && H.heads.length) {
      let first = -1, lastIdx = -1;
      H.heads.forEach(function (h, i) { if (h.key >= fromKey && h.key <= toKey) { if (first < 0) first = i; lastIdx = i; } });
      if (first < 0) return;
      start = H.heads[first].row;
      end = lastIdx + 1 < H.heads.length ? H.heads[lastIdx + 1].row - 1 : H.lastRow;
    }
    if (end < start) return;
    const range = t.sheet.getRange(start, 1, end - start + 1, 13);
    const backgrounds = CONFIG.SHOW_COLOR_FLAGS ? range.getBackgrounds() : null;
    const days = parseScheduleValues_(range.getDisplayValues(), today, backgrounds, start - 1, H.keyAt, H.badAt);
    Object.keys(days).forEach(function (k) {
      // A day listed in two tabs (the last days of December copied into the new year's tab): the tab for that year wins.
      if (!out[k] || (t.year && String(t.year) === k.slice(0, 4))) out[k] = days[k];
    });
  });
  return (SCHEDULE_MEMO[memoKey] = linkDecorPartners_(applyTruckSwitches_(out)));
}

/*
 * Truck + decor on one job: when a truck line and a decor line have the same contract on the same day (both deliveries
 * or both pickups), they share ONE report, the truck line's. The decor job gets shareKey (the truck job's key) and
 * shareVehicle; the truck job gets sharedWith (the decor lines). Either lead can fill it in or update it, and both crews
 * get the job counted. Two trucks (or two decor lines) on a job keep the usual Full / Times only reports.
 */
function linkDecorPartners_(days) {
  let roster = null;
  Object.keys(days).forEach(function (dk) {
    const groups = {};
    days[dk].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        delete j.shareKey; delete j.shareVehicle; delete j.sharedWith;
        if (!j.contract) return;
        const kind = /PU/.test(String(j.delPu || '')) && !/DEL/.test(String(j.delPu || '')) ? 'PU' : 'DEL';
        (groups[j.contract + '|' + kind] = groups[j.contract + '|' + kind] || []).push({ v: v, j: j });
      });
    });
    Object.keys(groups).forEach(function (g) {
      const list = groups[g];
      if (list.length < 2) return;
      roster = roster || readRoster_();
      const truck = [], decor = [];
      list.forEach(function (x) { (teamFor_(x.v.vehicle, x.v.crewText, roster) === 'Decor' ? decor : truck).push(x); });
      if (!truck.length || !decor.length) return;
      const main = truck[0];
      main.j.sharedWith = decor.map(function (x) { return x.v.vehicle; });
      decor.forEach(function (x) { x.j.shareKey = main.j.key; x.j.shareVehicle = main.v.vehicle; });
    });
  });
  return days;
}
/** The report a job is counted against: the truck's report for a decor line sharing one, otherwise its own. */
function repKey_(j) { return (j && j.shareKey) || (j && j.key); }

/**
 * The schedule tabs, oldest first: every tab named "Schedule" and a year ("Schedule 2026", "Schedule 2027", ...).
 * Start a new year by adding a tab named "Schedule 2027" in this same file. Falls back to the Settings name.
 */
let SCHED_TABS_MEMO = null;
function scheduleTabs_() {
  if (SCHED_TABS_MEMO) return SCHED_TABS_MEMO;
  const ss = SpreadsheetApp.getActive();
  let tabs = ss.getSheets().map(function (sh) {
    const m = String(sh.getName()).trim().match(/^Schedule\s+(20\d\d)$/i);
    return m ? { sheet: sh, name: sh.getName(), year: Number(m[1]) } : null;
  }).filter(Boolean).sort(function (a, b) { return a.year - b.year; });
  if (!tabs.length) {
    const sh = sheet_(CONFIG.SCHEDULE_TAB);
    const m = String(CONFIG.SCHEDULE_TAB).match(/(20\d\d)/);
    tabs = [{ sheet: sh, name: sh.getName(), year: m ? Number(m[1]) : 0 }];
  }
  return (SCHED_TABS_MEMO = tabs);
}
function isScheduleTab_(name) { return /^Schedule\s+20\d\d$/i.test(String(name || '').trim()) || name === CONFIG.SCHEDULE_TAB; }

/**
 * The day headers of one tab with their dates. Headers say "Tuesday 10/27" with no year, so the year comes from the tab:
 * the dates run in order from the top, so each header takes the year that keeps it closest to the one above it, and the
 * first header starts in the tab's year (or December of the year before, if that's how the tab begins).
 */
const SCHED_HEADS_MEMO = {};
function scheduleHeads_(t) {
  if (SCHED_HEADS_MEMO[t.name]) return SCHED_HEADS_MEMO[t.name];
  const sh = t.sheet, lastRow = sh.getLastRow();
  const col = lastRow ? sh.getRange(1, CONFIG.DAY_HEADER_COL, lastRow, 1).getDisplayValues() : [];
  const raw = [];
  col.forEach(function (v, i) {
    const m = v[0] ? String(v[0]).match(DAY_RE) : null;
    if (!m) return;
    const mo = Number(m[2]), d = Number(m[3]);
    let y = m[4] ? Number(m[4]) : 0;
    if (y && y < 100) y += 2000;
    raw.push({ row: i + 1, mo: mo, d: d, y: y });
  });
  const place = function (startYear) {
    let prev = null, inYear = 0;
    const out = raw.map(function (h) {
      let year = h.y;
      if (!year) {
        if (!prev) year = startYear;
        else {
          let best = null;
          [prev.getFullYear() - 1, prev.getFullYear(), prev.getFullYear() + 1].forEach(function (yy) {
            const diff = Math.abs(new Date(yy, h.mo - 1, h.d, 12).getTime() - prev.getTime());
            if (!best || diff < best.diff) best = { yy: yy, diff: diff };
          });
          year = best.yy;
        }
      }
      const dt = new Date(year, h.mo - 1, h.d, 12);
      if (dt.getMonth() !== h.mo - 1) return null;
      prev = dt;
      if (year === t.year) inYear++;
      return { row: h.row, key: dateKey_(dt) };
    }).filter(Boolean);
    return { list: out, inYear: inYear };
  };
  let heads;
  if (!t.year) {
    // No year in the tab name: the old way (each date closest to today).
    const today = new Date();
    heads = raw.map(function (h) { const x = findDayHeader_([col[h.row - 1][0]], today); return x ? { row: h.row, key: x.key } : null; }).filter(Boolean);
  } else {
    const a = place(t.year), b = place(t.year - 1);
    heads = (b.inYear > a.inYear ? b : a).list;
  }
  // A header out of order with the ones around it is a typo (e.g. "Wednesday 12/2" between Tuesday 11/3 and Thursday 11/5).
  // Its block is skipped, so it can't be merged into the real day. Fix the header in the sheet and it's read again.
  const badAt = {};
  heads = heads.filter(function (h, i) {
    const p = heads[i - 1], n = heads[i + 1];
    const bad = p && n && p.key <= n.key && (h.key < p.key || h.key > n.key);
    if (bad) { badAt[h.row] = true; console.warn('Schedule: skipped out-of-order day header "' + String(col[h.row - 1][0]).trim() + '" in row ' + h.row + ' of ' + t.name); }
    return !bad;
  });
  const keyAt = {};
  heads.forEach(function (h) { keyAt[h.row] = h.key; });
  const keys = heads.map(function (h) { return h.key; }).sort();
  return (SCHED_HEADS_MEMO[t.name] = { heads: heads, keyAt: keyAt, badAt: badAt, first: keys[0] || '', last: keys[keys.length - 1] || '', lastRow: lastRow });
}

function parseScheduleValues_(values, today, backgrounds, rowOffset, keyAt, badAt) {
  rowOffset = rowOffset || 0;
  const C = CONFIG.COL;
  const days = {};
  let curDay = null;
  let curVeh = null;

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    let header = findDayHeader_(row, today);
    if (header && badAt && badAt[r + rowOffset + 1]) { curDay = null; curVeh = null; continue; } // out-of-order header: skip its block
    if (header && keyAt && keyAt[r + rowOffset + 1]) header = { key: keyAt[r + rowOffset + 1], label: header.label }; // the year from the tab
    if (header) {
      curDay = days[header.key] || (days[header.key] = { key: header.key, label: header.label, vehicles: [], unlinked: [] });
      curVeh = null;
      continue;
    }
    if (!curDay) continue;

    if (cell_(row, C.PAID).toLowerCase() === 'paid') {
      const rawVeh = oneLine_(cell_(row, C.JOB));
      const vName = canonicalTruck_(rawVeh), crew = oneLine_(cell_(row, C.CREW_ITEMS));
      // The same truck listed again that day (a delivery now, the pickup later): one truck, with both jobs.
      const again = curDay.vehicles.filter(function (v) { return v.vehicle === vName; })[0];
      if (again) {
        if (crew && again.crewText.toLowerCase().indexOf(crew.toLowerCase()) === -1) again.crewText = (again.crewText ? again.crewText + ' ' : '') + crew;
        if (!again.trailer) again.trailer = trailerIn_(rawVeh);
        curVeh = again;
        continue;
      }
      curVeh = { vehicle: vName, typed: rawVeh, trailer: trailerIn_(rawVeh), crewText: crew, jobs: [], stops: [], seen: {} };
      curDay.vehicles.push(curVeh);
      continue;
    }
    if (!curVeh) continue;

    const link = cell_(row, C.LINK);
    const m = link.match(CONTRACT_RE) || link.match(CONTRACT_FALLBACK_RE);
    const jobText = cell_(row, C.JOB);
    if (!m) {
      if (jobText) {
        curDay.unlinked.push({ row: r + 1 + rowOffset, vehicle: curVeh.vehicle, job: firstLine_(jobText) });
        // A stop with no contract: key from its name + type, so it stays the same if rows move.
        const nm = firstLine_(jobText), kind = cell_(row, C.DELPU).toUpperCase();
        let sk = curDay.key + '|S-' + stopSlug_(nm + ' ' + kind) + '|' + curVeh.vehicle;
        for (let n = 2; curVeh.seen[sk]; n++) sk = curDay.key + '|S-' + stopSlug_(nm + ' ' + kind) + '-' + n + '|' + curVeh.vehicle;
        curVeh.seen[sk] = true;
        curVeh.stops.push({
          key: sk, dateKey: curDay.key, stop: true, jobName: nm, delPu: kind,
          address: oneLine_(cell_(row, C.ADDRESS)), notesFull: cell_(row, C.NOTES), timing: timingLines_(cell_(row, C.NOTES)),
          empTime: addAmPm_(oneLine_(cell_(row, C.EMP_TIME))), custArrival: addAmPm_(oneLine_(cell_(row, C.CUST_ARRIVAL))),
          contacts: String(jobText).split('\n').map(function (x) { return x.trim(); }).filter(String).slice(1),
          items: cell_(row, C.CREW_ITEMS), flags: flagsFor_(row, backgrounds ? backgrounds[r] : null),
          vehicle: curVeh.vehicle, crewText: curVeh.crewText, row: r + 1 + rowOffset,
        });
      }
      continue;
    }
    const contract = m[1];
    const kind = cell_(row, C.DELPU).toUpperCase();
    let key = curDay.key + '|' + contract + '|' + curVeh.vehicle;
    if (curVeh.seen[key]) {
      // Same contract twice on one truck: the same visit listed twice is one report, but a same-day delivery and
      // pickup are two jobs, each with its own times and report (the second one's key ends in ".PU" / ".DEL").
      if (curVeh.seen[key] === (kind || '-')) continue;
      const tag = (kind.replace(/[^A-Z]/g, '') || 'B');
      key = curDay.key + '|' + contract + '.' + tag + '|' + curVeh.vehicle;
      if (curVeh.seen[key]) continue;
    }
    curVeh.seen[key] = kind || '-';

    curVeh.jobs.push({
      key: key,
      dateKey: curDay.key,
      contract: contract,
      jobName: firstLine_(jobText) || link.split('(')[0].trim(),
      delPu: cell_(row, C.DELPU).toUpperCase(),
      pic: oneLine_(cell_(row, C.PIC)),
      address: oneLine_(cell_(row, C.ADDRESS)),
      notes: oneLine_(cell_(row, C.NOTES)),
      notesFull: cell_(row, C.NOTES),
      timing: timingLines_(cell_(row, C.NOTES)),
      empTime: addAmPm_(oneLine_(cell_(row, C.EMP_TIME))),
      custArrival: addAmPm_(oneLine_(cell_(row, C.CUST_ARRIVAL))),
      dayOf: dayOfContact_(jobText, cell_(row, C.NOTES)),
      contacts: String(jobText).split('\n').map(function (x) { return x.trim(); }).filter(String).slice(1),
      items: cell_(row, C.CREW_ITEMS),
      load: summarizeItems_(cell_(row, C.CREW_ITEMS)),
      flags: flagsFor_(row, backgrounds ? backgrounds[r] : null),
      vehicle: curVeh.vehicle,
      crewText: curVeh.crewText,
      row: r + 1 + rowOffset,
    });
  }
  Object.keys(days).forEach(function (k) {
    days[k].vehicles.forEach(function (v) { delete v.seen; });
  });
  return days;
}

function stopSlug_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'stop'; }
/** A stop for the crew app: its details and the items to carry, no report. */
function stopPublic_(s) {
  return { key: s.key, stop: true, jobName: s.jobName, delPu: s.delPu, address: s.address, empTime: s.empTime, custArrival: s.custArrival,
    timing: s.timing, flags: s.flags, contacts: s.contacts, notes: s.notesFull, itemsText: s.items };
}
function cell_(row, col) { return String(row[col - 1] == null ? '' : row[col - 1]).trim(); }
function oneLine_(s) { return String(s).replace(/\s*\n\s*/g, ' ').replace(/\s+/g, ' ').trim(); }
function firstLine_(s) {
  const lines = String(s).split('\n').map(function (x) { return x.trim(); }).filter(String);
  return lines.length ? lines[0] : '';
}

/* ---------- Job details for the crew page ---------- */

const TIME_HINT_RE = /\b\d{1,2}(:\d{2})?\s*(a\.?m\.?|p\.?m\.?)\b|\bnoon\b|\bmidnight\b|\b(before|after|by|until|no later than)\s+\d|\bmins?\b.*\bbefore\b|\bwindows?\b/i;

/** Lines of the Notes cell that mention a time, window or deadline. */
function timingLines_(text) {
  return String(text || '').split('\n').map(function (x) { return x.trim(); })
    .filter(function (l) { return l && TIME_HINT_RE.test(l); });
}

const FLAG_TEXT = {
  yellow: "Client hasn't paid - don't deliver without owner approval",
  orange: 'Collect payment on delivery',
  purple: 'Delivery / pickup time changed',
  red: 'Job added',
  green: 'Customer called',
  blue: 'Has an account',
};

/** Names the color family of a cell background, ignoring white, grey and very pale shades. */
function colorName_(hex) {
  const m = String(hex || '').match(/^#?([0-9a-f]{6})$/i);
  if (!m) return '';
  const n = parseInt(m[1], 16);
  const r = ((n >> 16) & 255) / 255, g = ((n >> 8) & 255) / 255, b = (n & 255) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min, l = (max + min) / 2;
  if (d < 0.12) return '';
  if (d / (1 - Math.abs(2 * l - 1)) < 0.25) return '';
  let h = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  h *= 60;
  if (h < 0) h += 360;
  if (h < 15 || h >= 335) return 'red';
  if (h < 42) return 'orange';
  if (h < 70) return 'yellow';
  if (h < 170) return 'green';
  if (h < 255) return 'blue';
  return 'purple';
}

/** Status labels from the Paid column and the colors on Paid, Items and Notes. */
function flagsFor_(row, bgRow) {
  const C = CONFIG.COL;
  const found = {};
  if (/^no$/i.test(cell_(row, C.PAID))) found.yellow = true;
  if (bgRow) {
    [C.PAID, C.CREW_ITEMS, C.NOTES].forEach(function (col) {
      const c = colorName_(bgRow[col - 1]);
      if (c && (c !== 'blue' || col === C.PAID)) found[c] = true;
    });
  }
  return ['yellow', 'orange', 'purple', 'red', 'green', 'blue']
    .filter(function (c) { return found[c]; })
    .map(function (c) { return { color: c, text: FLAG_TEXT[c] }; });
}

/* ---------- AM / PM and day-of contact ---------- */

function fmtClock_(h24, min) {
  const ap = h24 >= 12 ? 'PM' : 'AM';
  const h = h24 % 12 || 12;
  return h + (min ? ':' + String(min).padStart(2, '0') : '') + ' ' + ap;
}

/** Hour (1-12) without AM/PM on a work schedule: 6-11 read as morning, 12 and 1-5 as afternoon. */
function guessStart24_(h) {
  if (h === 12) return 12;
  if (h >= 6 && h <= 11) return h;
  return h + 12;
}

/** "8-6" -> "8 AM - 6 PM", "Thurs 8-12" -> "Thurs 8 AM - 12 PM", "10:30" -> "10:30 AM". Times that already say AM/PM are kept. */
function addAmPm_(text) {
  if (!text) return text;
  const toH24 = function (h, ap) {
    if (!ap) return null;
    const pm = /^p/i.test(ap);
    return (h % 12) + (pm ? 12 : 0);
  };
  let out = String(text).replace(
    /\b(\d{1,2})(?::(\d{2}))?\s*(a\.?m\.?|p\.?m\.?)?\s*(?:-|–|to)\s*(\d{1,2})(?::(\d{2}))?\s*(a\.?m\.?|p\.?m\.?)?(?![\d\w])/gi,
    function (all, h1, m1, ap1, h2, m2, ap2) {
      h1 = Number(h1); h2 = Number(h2);
      if (h1 > 12 || h2 > 12 || h1 === 0 || h2 === 0) return all;
      m1 = Number(m1 || 0); m2 = Number(m2 || 0);
      let s = toH24(h1, ap1);
      let e = toH24(h2, ap2);
      if (s === null && e !== null) {
        s = guessStart24_(h1);
        if (s * 60 + m1 > e * 60 + m2) s -= 12;
        if (s < 0) s += 12;
      }
      if (s === null) s = guessStart24_(h1);
      if (e === null) {
        e = h2 % 12;
        while (e * 60 + m2 <= s * 60 + m1) e += 12;
        if (e > 23) e -= 12;
      }
      return fmtClock_(s, m1) + ' - ' + fmtClock_(e, m2);
    });
  out = out.replace(/(^|[^\d:])(\d{1,2}):(\d{2})(?!\s*(?:a\.?m|p\.?m|\d))/gi, function (all, pre, h, m) {
    h = Number(h);
    if (h === 0 || h > 12) return all;
    return pre + fmtClock_(guessStart24_(h), Number(m));
  });
  return out;
}

const PHONE_RE = /\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}/;

/** Day-of contact: "DOC:" lines in the job cell and "Contact:" lines in Notes, with their phone numbers. */
function dayOfContact_(jobText, notes) {
  const out = [];
  const seen = {};
  const add = function (line) {
    const clean = line.replace(/^\s*(doc|day[- ]of(?: contact)?|contact)\s*[:\-]\s*/i, '').trim();
    const key = (clean.match(PHONE_RE) || [clean])[0].replace(/\D/g, '') || clean.toLowerCase();
    if (clean && !seen[key]) { seen[key] = true; out.push(clean); }
  };
  const scan = function (text, re) {
    const lines = String(text || '').split('\n').map(function (x) { return x.trim(); }).filter(String);
    lines.forEach(function (l, i) {
      if (!re.test(l)) return;
      let line = l;
      if (!PHONE_RE.test(line) && lines[i + 1] && PHONE_RE.test(lines[i + 1]) && lines[i + 1].replace(PHONE_RE, '').trim().length < 4) {
        line += ' ' + lines[i + 1];
      }
      add(line);
    });
  };
  scan(jobText, /^\s*(doc|day[- ]of)\b/i);
  scan(notes, /\b(contact|doc)\s*:/i);
  return out;
}

function jobPublic_(j, status) {
  return {
    key: j.key, contract: j.contract, jobName: j.jobName, delPu: j.delPu, address: j.address, status: status,
    empTime: j.empTime, custArrival: j.custArrival, timing: j.timing, flags: j.flags,
    contacts: j.contacts, notes: j.notesFull, dayOf: j.dayOf, load: crewLoad_(j.load), movedFrom: j.movedFrom || '',
    shareKey: j.shareKey || '', shareVehicle: j.shareVehicle || '', sharedWith: j.sharedWith || null,
    handoff: /PU/.test(j.delPu || '') ? handoffFor_(j) : null,
  };
}

/** Load info for the crew app: size and item categories only, no quantities or item list. */
function crewLoad_(load) {
  if (!load) return null;
  return { size: load.size, groups: load.groups.map(function (g) { return { name: g.name }; }) };
}

/* ---------- Item summary and load size ---------- */
/*
 * Groups the schedule's item list into a short summary ("240 Chairs, 30 Tables, 1 Tent 30'x45'") and gives
 * the job "load points" so it can be called Light, Mid or Large. Points are a rough guide to truck space and
 * labor: tents and floors count by size, chairs a little each, linens very little.
 */
const ITEM_GROUPS = [
  { key: 'tents', label: 'Tent', plural: 'Tents', re: /\btents?\b|canopy|marquee|sailcloth|starlight|clear ?span/i, not: /stake|side ?wall|\bside\b|window|liner|leg drape|ballast|\blight|rigging|package/i, pts: 'tent' },
  { key: 'tentParts', label: 'Tent part', plural: 'Tent parts', re: /stake|side ?wall|\bside\b|ballast|\bweights?\b|liner|leg drape|window|rigging|tent/i, pts: 0.3 },
  { key: 'floor', label: 'Floor / stage', plural: 'Floor & stage', re: /dance floor|stage|carpet|ramp|sub ?floor|flooring|platform/i, not: /skirt|step/i, pts: 'floor' },
  { key: 'tables', label: 'Table', plural: 'Tables', re: /table/i, not: /cloth|linen|runner|skirt|overlay|cover|draping|behind|\bon table\b/i, pts: 1 },
  { key: 'chairs', label: 'Chair', plural: 'Chairs', re: /chair/i, not: /cushion|cover|sash|pad/i, pts: 0.15 },
  { key: 'bars', label: 'Bar / lounge piece', plural: 'Bars & lounge', re: /\bbars?\b|etagere|lounge|sofa|couch|ottoman|tower|shelf|shelves/i, pts: 3 },
  { key: 'decor', label: 'Decor', plural: 'Decor & florals', re: /votive|candle|floral|flower|garland|\bvases?\b|bouquet|boutonni|wristlet|corsage|candelabra|centerpiece|compote|greenery|petal|charger/i, pts: 0.1 },
  { key: 'linens', label: 'Linen', plural: 'Linens', re: /linen|polyester|tablecloth|napkin|runner|overlay|skirt|cushion|\bpads?\b|cover|sash|spandex|satin|lamour|\bround\b|rectangle/i, pts: 0.05 },
  { key: 'drape', label: 'Drape piece', plural: 'Drape & walls', re: /drape|voile|sheer|upright|cross ?bar|\bbase\b|valance|pipe|backdrop|wall/i, pts: 0.2 },
  { key: 'lighting', label: 'Lighting / power', plural: 'Lighting & power', re: /light|bistro|edison|strand|chandelier|cord|generator|lantern/i, pts: 0.5 },
  { key: 'heat', label: 'Heater / fan', plural: 'Heaters & fans', re: /heater|propane|\bfans?\b|cooler|air condition/i, pts: 1 },
  { key: 'other', label: 'Other item', plural: 'Other', re: /./, pts: 0.5 },
];

function sizeArea_(text) {
  const m = String(text).match(/(\d+(?:\.\d+)?)\s*'?\s*x\s*(\d+(?:\.\d+)?)\s*'?/i);
  return m ? { a: Number(m[1]) * Number(m[2]), label: m[1] + "'x" + m[2] + "'" } : null;
}

function loadSize_(points) {
  if (points >= CONFIG.LOAD_LARGE) return 'Large';
  if (points >= CONFIG.LOAD_MID) return 'Mid';
  return 'Light';
}

function summarizeItems_(text) {
  const out = { groups: [], points: 0, size: 'Light' };
  if (!text) return out;
  const byKey = {};
  // Section headings on their own line ("Cake Table", "Head Table Decor") are labels, not items.
  const lines = String(text).split('\n').map(function (l) { return l.trim(); }).filter(String);
  const isHeading = function (l, i) {
    return i < lines.length - 1 && !/[,;(]/.test(l) && !/\d\s*'?\s*x\s*\d/i.test(l) &&
      (/:$/.test(l) || l.replace(/[^a-z\s-]/gi, '').trim().split(/\s+/).length <= 5);
  };
  lines.filter(function (l, i) { return !isHeading(l, i); }).join('\n').split(/,|\n|;/).forEach(function (raw) {
    let seg = raw.replace(/\*/g, '').trim();
    if (!seg) return;
    if (/:\s*\S/.test(seg) && !/^\(?\d/.test(seg)) seg = seg.slice(seg.lastIndexOf(':') + 1).trim();
    const q = seg.match(/^\((\d+)\)\s*/);
    const qty = q ? Number(q[1]) : 1;
    const name = q ? seg.slice(q[0].length) : seg;
    if (!/[a-z]/i.test(name)) return;
    const g = ITEM_GROUPS.find(function (x) { return x.re.test(name) && !(x.not && x.not.test(name)); });
    let pts = g.pts;
    const area = sizeArea_(name);
    if (pts === 'tent') pts = area ? Math.max(10, area.a / 40) : 15;
    else if (pts === 'floor') pts = area ? Math.max(2, area.a / 80) : 2;
    out.points += pts * qty;
    const e = byKey[g.key] || (byKey[g.key] = { key: g.key, label: g.label, plural: g.plural, qty: 0, sizes: [] });
    e.qty += qty;
    if (g.key === 'tents' && area) e.sizes.push(area.label);
  });
  out.points = Math.round(out.points);
  out.size = loadSize_(out.points);
  out.groups = ITEM_GROUPS.map(function (g) { return byKey[g.key]; }).filter(Boolean).map(function (e) {
    const name = e.qty === 1 ? e.label : e.plural;
    const sizes = e.sizes.length ? ' (' + e.sizes.join(', ') + ')' : '';
    const crewName = (e.key === 'tents' ? (e.qty === 1 ? 'Tent' : 'Tents') : e.plural) + sizes;
    if (e.key === 'tentParts') return { key: e.key, name: 'Tent parts', text: 'Tent parts' };
    return { key: e.key, name: crewName, text: e.qty + ' ' + name + sizes };
  });
  return out;
}

function truckLoad_(jobs) {
  const pts = jobs.reduce(function (n, j) { return n + (j.load ? j.load.points : 0); }, 0);
  return { points: pts, size: loadSize_(pts) };
}

function isExcluded_(job) {
  const notes = (job.notes || '').toLowerCase();
  return CONFIG.EXCLUDE_NOTE_PATTERNS.some(function (p) { return notes.indexOf(String(p).toLowerCase()) !== -1; });
}

function findJob_(key) {
  const dk = String(key).split('|')[0];
  const day = readSchedule_(dk)[dk];
  if (!day) return null;
  for (let i = 0; i < day.vehicles.length; i++) {
    const job = day.vehicles[i].jobs.find(function (j) { return j.key === key; });
    if (job) return job;
  }
  return null;
}
