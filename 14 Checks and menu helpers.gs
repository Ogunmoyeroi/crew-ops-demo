/* ============================== Missing-report check ============================== */

function morningCheck() {
  try { syncFleetFromSchedule_(); } catch (e) { console.error('Trucks: ' + e); }
  try {
    if (hbConnected_()) syncHomebase_(CONFIG.HOMEBASE_SYNC_DAYS);
    else processHomebase_();
  } catch (e) { console.error('Homebase: ' + e); }
  try {
    ensureScoreTrigger_();
    refreshScoresTab();
    if (new Date().getDate() === 1) sendMonthlyScores_();
  } catch (e) {
    console.error('Scores: ' + e);
  }
  try { siteMapReminders_(); } catch (e) { console.error('Site map reminders: ' + e); }
  const yKey = dateKey_(addDays_(new Date(), -1));
  try { writeTimeline_(yKey); } catch (e) { console.error('Timeline: ' + e); }
  const res = checkDate_(yKey);
  if (!res.found) return; // no day block (e.g. a day off)
  let att = '';
  try { att = attendanceEmailHtml_(yKey); } catch (e) { console.error('Attendance email: ' + e); }
  MailApp.sendEmail({ to: CONFIG.ALERT_EMAILS.join(','), subject: res.subject, htmlBody: res.html + att });
  try { pushMorningSummary_(res); } catch (e) { console.error('Push: ' + e); }
  try { if (pushOn_()) ensurePushTrigger_(); } catch (e) { console.error('Push trigger: ' + e); }
}

function checkDate_(key) {
  const day = readSchedule_(key)[key];
  if (!day) return { found: false, subject: 'No day block for ' + niceDate_(key), html: '', text: 'No day block found on the schedule for ' + niceDate_(key) + '.' };

  const reports = readReports_(key).filter(function (r) { return r.date === key && !inactive_(r.status); });
  const expected = [];
  day.vehicles.forEach(function (v) {
    v.jobs.forEach(function (j) { if (!isExcluded_(j)) expected.push(j); });
  });
  const expectedKeys = {};
  expected.forEach(function (j) { expectedKeys[j.key] = true; });
  const reportKeys = {};
  reports.forEach(function (r) { reportKeys[r.key] = true; });

  const used = {};
  const missing = [];
  expected.forEach(function (j) {
    if (reportKeys[repKey_(j)]) { used[repKey_(j)] = true; return; }
    // Truck was swapped after the report went in: accept a report for the same contract from another truck.
    const alt = reports.find(function (r) { return r.contract === j.contract && !used[r.key] && !expectedKeys[r.key]; });
    if (alt) { used[alt.key] = true; return; }
    missing.push(j);
  });
  const notDone = reports.filter(function (r) { return r.status === 'Not Completed'; });

  const log = readTruckLog_(key);
  const trucks = day.vehicles.filter(function (v) {
    return v.jobs.some(function (j) { return !isExcluded_(j); });
  }).map(function (v) {
    const o = log[key + '|' + v.vehicle];
    const done = truckDone_(o);
    const miss = [];
    if (!done.start) miss.push('start of day');
    if (!done.end) miss.push('end of day');
    return {
      vehicle: v.vehicle, crew: v.crewText, driver: o ? o['Driver'] : '',
      out: o ? o['Time Out'] : '', inn: o ? o['Time In'] : '',
      miles: o ? o['Miles Driven'] : '', hours: o ? o['Hours Out'] : '', missing: miss.join(' + '),
      fuel: !o || !o['Fueled Up'] ? '' : o['Fueled Up'] === 'Yes' ? (o['Fuel Photo'] ? 'Yes (photo)' : 'Yes') : 'No: ' + (o['No Fuel Reason'] || 'no reason'),
      bedUrl: o && o['Truck Bed Photo'] ? String(o['Truck Bed Photo']).split('\n').pop() : '',
      bedSkip: o ? o['Truck Photo Skipped'] : '',
    };
  });
  const trucksMissing = trucks.filter(function (t) { return t.missing; });

  const label = niceDate_(key);
  const subject = (missing.length
    ? 'Job reports for ' + label + ': ' + missing.length + ' missing'
    : 'Job reports for ' + label + ': all ' + expected.length + ' in') +
    (trucksMissing.length ? ', ' + trucksMissing.length + ' truck time sheet' + (trucksMissing.length === 1 ? '' : 's') + ' incomplete' : '');

  let html = '<div style="font-family:Arial,sans-serif;font-size:14px">';
  html += '<p><b>' + label + '</b>: ' + (expected.length - missing.length) + ' of ' + expected.length + ' job reports submitted.</p>';
  if (missing.length) {
    html += '<h3 style="margin-bottom:4px">Missing reports</h3><table cellpadding="6" style="border-collapse:collapse">';
    html += '<tr style="background:#eee"><th align="left">Truck / Cart</th><th align="left">Crew</th><th align="left">Job</th><th align="left">Contract</th><th align="left">Del/PU</th></tr>';
    missing.forEach(function (j) {
      html += '<tr><td>' + esc_(j.vehicle) + '</td><td>' + esc_(j.crewText) + '</td><td>' + esc_(j.jobName) + '</td><td>' + j.contract + '</td><td>' + esc_(j.delPu) + '</td></tr>';
    });
    html += '</table>';
  }
  if (notDone.length) {
    html += '<h3 style="margin-bottom:4px">Marked "didn\'t get to it"</h3><ul>';
    notDone.forEach(function (r) { html += '<li>' + esc_(r.vehicle) + ': ' + esc_(r.jobName) + ' (' + esc_(r.reason) + ', by ' + esc_(r.by) + ')</li>'; });
    html += '</ul>';
  }
  if (trucks.length) {
    html += '<h3 style="margin-bottom:4px">Truck time sheets</h3><table cellpadding="6" style="border-collapse:collapse">';
    html += '<tr style="background:#eee"><th align="left">Truck / Cart</th><th align="left">Driver</th><th align="left">Out</th><th align="left">In</th><th align="left">Miles</th><th align="left">Hours</th><th align="left">Fueled</th><th align="left">Truck bed</th><th align="left">Missing</th></tr>';
    trucks.forEach(function (t) {
      html += '<tr><td>' + esc_(t.vehicle) + '</td><td>' + esc_(t.driver) + '</td><td>' + esc_(t.out) + '</td><td>' + esc_(t.inn) +
        '</td><td>' + esc_(t.miles) + '</td><td>' + esc_(t.hours) + '</td><td' + (/^No/.test(t.fuel) ? ' style="color:#c62828"' : '') + '>' + esc_(t.fuel) +
        '</td><td>' + (t.bedUrl ? '<a href="' + esc_(t.bedUrl) + '">View photo</a>' : t.bedSkip ? '<span style="color:#c62828">Skipped: ' + esc_(t.bedSkip) + '</span>' : '') +
        '</td><td style="color:#c62828">' + esc_(t.missing) + '</td></tr>';
    });
    html += '</table>';
  }
  if (day.unlinked.length) {
    html += '<h3 style="margin-bottom:4px">Schedule rows with no Goodshuffle link (not tracked)</h3><ul>';
    day.unlinked.forEach(function (u) { html += '<li>Row ' + u.row + ': ' + esc_(u.vehicle) + ' - ' + esc_(u.job) + '</li>'; });
    html += '</ul>';
  }
  html += '</div>';

  const text = subject +
    (missing.length ? '\n\nMissing:\n' + missing.map(function (j) { return '- ' + j.vehicle + ' (' + j.crewText + '): ' + j.jobName + ' #' + j.contract; }).join('\n') : '') +
    (trucksMissing.length ? '\n\nTruck time sheets incomplete:\n' + trucksMissing.map(function (t) { return '- ' + t.vehicle + ' (' + t.crew + '): ' + t.missing; }).join('\n') : '') +
    (notDone.length ? '\n\nDidn\'t get to it:\n' + notDone.map(function (r) { return '- ' + r.vehicle + ': ' + r.jobName + ' (' + r.reason + ')'; }).join('\n') : '') +
    (day.unlinked.length ? '\n\nRows with no Goodshuffle link (crews see these as stops, no report needed):\n' + day.unlinked.map(function (u) { return '- Row ' + u.row + ': ' + u.job; }).join('\n') : '');

  return { found: true, subject: subject, html: html, text: text, missing: missing };
}

function eveningNudge() {
  const key = dateKey_(new Date());
  const day = readSchedule_(key)[key];
  if (!day) return;
  const status = reportStatusByKey_(key);
  const roster = readRoster_();
  const log = readTruckLog_(key);
  const url = ScriptApp.getService().getUrl();
  const byEmail = {};
  day.vehicles.forEach(function (v) {
    const route = v.jobs.filter(function (j) { return !isExcluded_(j); });
    if (!route.length) return;
    const items = route.filter(function (j) { return !status[repKey_(j)]; }).map(function (j) { return v.vehicle + ': ' + j.jobName; });
    const done = truckDone_(log[key + '|' + v.vehicle]);
    if (!done.end) items.push(v.vehicle + ': truck time sheet (' + (done.start ? 'end of day mileage and time in' : 'mileage and times') + ')');
    if (!items.length) return;
    parseCrew_(v.crewText, roster).members.forEach(function (m) {
      if (!m.email || !m.active) return;
      if (!byEmail[m.email]) byEmail[m.email] = { name: m.name, items: [] };
      items.forEach(function (i) { byEmail[m.email].items.push(i); });
    });
  });
  Object.keys(byEmail).forEach(function (email) {
    const o = byEmail[email];
    MailApp.sendEmail({
      to: email,
      subject: 'Reminder: job reports and time sheets still open for today',
      htmlBody: '<p>Hi ' + esc_(o.name) + ', these are still open for today:</p><ul><li>' +
        o.items.map(esc_).join('</li><li>') + '</li></ul><p><a href="' + url + '">Open job reports</a></p>',
    });
  });
}

/* ============================== Menu helpers (testing) ============================== */

function promptDate_(title, fallbackOffset) {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(title, 'Enter a date like 10/28 (leave blank for ' + (fallbackOffset === 0 ? 'today' : 'yesterday') + ')', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  const text = res.getResponseText().trim();
  if (!text) return dateKey_(addDays_(new Date(), fallbackOffset));
  const h = findDayHeader_(['Day ' + text], new Date());
  if (!h) { ui.alert('Could not read that date. Use the format 10/28.'); return null; }
  return h.key;
}

function previewJobs() {
  const key = promptDate_('Preview jobs', 0);
  if (!key) return;
  const day = readSchedule_(key)[key];
  const roster = readRoster_();
  let html = '<div style="font-family:Arial,sans-serif;font-size:13px">';
  if (!day) {
    html += '<p>No day block found for ' + niceDate_(key) + '.</p>';
  } else {
    html += '<p><b>' + esc_(day.label) + '</b></p>';
    day.vehicles.forEach(function (v) {
      const crew = parseCrew_(v.crewText, roster);
      html += '<p style="margin:10px 0 2px"><b>' + esc_(v.vehicle) + '</b> - ' + teamFor_(v.vehicle, v.crewText, roster) +
        ' - crew: ' + esc_(v.crewText || '(none)') +
        (crew.unknown.length ? ' <span style="color:#b45309">(not on roster: ' + esc_(crew.unknown.join(', ')) + ')</span>' : '') + '</p>';
      if (!v.jobs.length) html += '<div style="color:#777">No jobs</div>';
      v.jobs.forEach(function (j) {
        html += '<div>&bull; ' + esc_(j.jobName) + ' - #' + j.contract + ' - ' + esc_(j.delPu) +
          (isExcluded_(j) ? ' <i>(excluded)</i>' : '') +
          (j.flags.length ? ' <span style="color:#a15c07">[' + j.flags.map(function (f) { return esc_(f.text); }).join('; ') + ']</span>' : '') +
          (j.timing.length ? '<div style="margin-left:14px;color:#1f6feb">Timing: ' + j.timing.map(esc_).join(' / ') + '</div>' : '') +
          '<div style="margin-left:14px;color:#555">Load: <b>' + j.load.size + '</b> (' + j.load.points + ' pts) - ' +
          esc_(j.load.groups.map(function (g) { return g.text; }).join(', ') || 'no items') + '</div></div>';
      });
    });
    if (day.unlinked.length) {
      html += '<p style="color:#c62828"><b>Rows without a Goodshuffle link:</b><br>' +
        day.unlinked.map(function (u) { return 'Row ' + u.row + ': ' + esc_(u.job); }).join('<br>') + '</p>';
    }
  }
  html += '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(640).setHeight(520), 'Jobs found on the schedule');
}

function runMissingCheckPrompt() {
  const key = promptDate_('Check missing reports', -1);
  if (!key) return;
  const res = checkDate_(key);
  SpreadsheetApp.getUi().alert(res.text || res.subject);
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
