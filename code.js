// BLW Calendar & Readiness Hub — Google Apps Script (Server-Filtered Sync)
// Deploy as Web App: Execute as "Me", Who has access: "Anyone"
const SHEET_ID = '1emCacLuFymUSfjpmC4-b7k4Vj-PxmD2huW3qHbwfo8A';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const uname = String((e && e.parameter && e.parameter.username) || '').trim().toLowerCase();
  const pin = String((e && e.parameter && e.parameter.pin) || '').trim();
  const users = readUsers_(ss);
  const me = users.find(u => u.active && u.username.toLowerCase() === uname && String(u.pin) === pin);
  if (!me) return jsonOut_({ error: 'Unauthorized' });

  const isAdmin = me.role === 'Admin';
  const can = k => isAdmin || ['View','Edit'].indexOf((me.access && me.access[k]) || (me.customAccess && me.customAccess[k]) || 'None') >= 0;
  const modules = readModules_(ss);
  const allChecklists = readSheetObjects_(ss, 'Action Checklists').map(r => ({
    id: r['Task ID'], parentModule: r['Parent Module'], parentId: r['Parent ID'],
    parentTitle: r['Parent Title'], taskText: r['Task Text'], assignedTo: r['Assigned To'],
    dueDate: fmtIso_(r['Due Date']), status: r['Status'] || 'Pending', notes: r['Notes'] || ''
  }));

  const payload = {
    users: isAdmin ? users : [me],
    modules: modules,
    staff: can('staff') ? readStaff_(ss) : [],
    meetings: can('meetings') ? readMeetings_(ss) : [],
    protocol: can('protocol') ? readProtocol_(ss) : [],
    blwHolidays: can('blw_calendar') ? readBlwHolidays_(ss) : [],
    nitya: can('nitya') ? readNitya_(ss) : [],
    checklists: allChecklists.filter(t => can(t.parentModule)),
    customData: {}
  };

  modules.forEach(m => {
    if (['staff','meetings','protocol','blw_calendar','nitya'].indexOf(m.key) === -1 && can(m.key)) {
      payload.customData[m.key] = readSheetObjects_(ss, m.sheetName).map(r => ({
        id: r['ID'] || '', title: r['Title'] || '', date: fmtIso_(r['Date']), notes: r['Notes'] || ''
      }));
    }
  });
  return jsonOut_(payload);
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const body = JSON.parse(e.postData.contents || '{}');
  const users = readUsers_(ss);
  const auth = body.auth || {};
  const me = users.find(u => u.active && u.username.toLowerCase() === String(auth.username || '').toLowerCase() && String(u.pin) === String(auth.pin || ''));
  if (!me) return jsonOut_({ error: 'Unauthorized' });

  if (body.action === 'upsertChecklist') {
    const sh = ss.getSheetByName('Action Checklists');
    const t = body.task;
    upsertById_(sh, 1, t.id, [t.id, t.parentModule, t.parentId, t.parentTitle, t.taskText, t.assignedTo, t.dueDate, t.status, t.notes]);
  } else if (body.action === 'updateNityaStatus') {
    const sh = ss.getSheetByName('Nitya');
    const vals = sh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === String(body.id)) { sh.getRange(i + 1, 8).setValue(body.status); break; }
    }
  } else if (body.action === 'upsertUser' && me.role === 'Admin') {
    const sh = ss.getSheetByName('App Users');
    const u = body.user;
    upsertById_(sh, 1, u.id, [u.id, u.username, u.displayName, u.designation, "'" + u.pin, u.role, u.active ? 'Yes' : 'No', u.access.staff || 'None', u.access.meetings || 'None', u.access.protocol || 'None', JSON.stringify(u.customAccess || {}), u.access.blw_calendar || 'None', u.access.nitya || 'None']);
  } else if (body.action === 'saveModule' && me.role === 'Admin') {
    const sh = ss.getSheetByName('App Modules');
    const m = body.module;
    upsertById_(sh, 1, m.key, [m.key, m.label, m.sheetName, m.icon || 'folder', m.active ? 'Yes' : 'No', m.desc || '']);
    if (!ss.getSheetByName(m.sheetName)) {
      const ns = ss.insertSheet(m.sheetName);
      ns.appendRow(['ID', 'Title', 'Date', 'Notes']);
      ns.setFrozenRows(1);
    }
  } else if (body.action === 'addRecord') {
    appendModuleRecord_(ss, body.module, body.record);
  }
  return jsonOut_({ ok: true });
}

function appendModuleRecord_(ss, mod, r) {
  if (mod === 'staff') ss.getSheetByName('Staff Leave & Duty').appendRow([r.id, r.staffName, r.designation, r.category, r.subtype, r.dateFrom, r.dateTo, r.durationDays, r.gmInformed, r.status, r.substitute, r.receivedAt, r.source, r.remarks]);
  else if (mod === 'meetings') ss.getSheetByName('Meetings & Events').appendRow([r.id, r.type, r.title, r.date, r.startTime, '', r.venue, r.organizer, '', '', '', r.status, r.source, r.remarks]);
  else if (mod === 'protocol') ss.getSheetByName('Protocol Requests').appendRow([r.id, r.category, r.eventDate, r.startTime, '', r.location, r.visitors, r.totalPersons, '', '', '', '', '', r.linkedRoom, r.status, '', '', r.source, r.remarks]);
  else if (mod === 'nitya') ss.getSheetByName('Nitya').appendRow([r.id, r.entryType, r.title, r.subject, r.date, r.time, r.priority, r.status, r.location, r.source, r.notes]);
}

function upsertById_(sh, idCol, idVal, rowArr) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][idCol - 1]) === String(idVal)) { sh.getRange(i + 1, 1, 1, rowArr.length).setValues([rowArr]); return; }
  }
  sh.appendRow(rowArr);
}

function readSheetObjects_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getDataRange().getValues();
  const hdr = vals[0];
  return vals.slice(1).map(row => { const o = {}; hdr.forEach((h, i) => o[h] = row[i]); return o; });
}

function readUsers_(ss) {
  return readSheetObjects_(ss, 'App Users').map(r => ({
    id: r['User ID'], username: String(r['Username'] || ''), displayName: r['Display Name'], designation: r['Designation'],
    pin: String(r['PIN'] || ''), role: r['Role'] || 'User', active: String(r['Active']) === 'Yes',
    access: { staff: r['Staff Leave Access'] || 'None', meetings: r['Meetings Access'] || 'None', protocol: r['Protocol Access'] || 'None', blw_calendar: r['BLW Calendar Access'] || 'None', nitya: r['Nitya Access'] || 'None' },
    customAccess: JSON.parse(r['Custom Tabs Access'] || '{}')
  }));
}

function readModules_(ss) {
  return readSheetObjects_(ss, 'App Modules').map(r => ({
    key: r['Module Key'], label: r['Display Label'], sheetName: r['Sheet Tab Name'],
    icon: r['Icon'] || 'folder', active: String(r['Active']) === 'Yes', desc: r['Description'] || ''
  }));
}

function readStaff_(ss) {
  return readSheetObjects_(ss, 'Staff Leave & Duty').map(r => ({
    id: r['Staff Log ID'], staffName: r['Staff Name'], designation: r['Designation'], category: r['Category'],
    subtype: r['Leave / Duty Subtype'], dateFrom: fmtIso_(r['Date From']), dateTo: fmtIso_(r['Date To']),
    durationDays: Number(r['Duration (Days)'] || 1), gmInformed: r['GM Informed'], status: r['Status'],
    substitute: r['Substitute / Look-After'], receivedAt: r['Request Received At'], source: r['Source / Channel'], remarks: r['Remarks']
  }));
}

function readMeetings_(ss) {
  return readSheetObjects_(ss, 'Meetings & Events').map(r => ({
    id: r['Event ID'], type: r['Type'], title: r['Title'], date: fmtIso_(r['Date']), startTime: r['Start Time'],
    venue: r['Venue / Room'], organizer: r['Organizer / Host'], status: r['Status'], source: r['Source / Channel'], remarks: r['Remarks / Agenda / Dress Code']
  }));
}

function readProtocol_(ss) {
  return readSheetObjects_(ss, 'Protocol Requests').map(r => ({
    id: r['Protocol ID'], category: r['Category'], eventDate: fmtIso_(r['Event Date']), startTime: r['Start Time'],
    location: r['Location / Venue / Temple'], visitors: r['Visitor / Devotee Names'], totalPersons: Number(r['Total Persons'] || 1),
    linkedRoom: r['Linked Room / OGH Ref'], status: r['Status'], source: r['Source / Channel'], remarks: r['Remarks / Itinerary Details']
  }));
}

function readBlwHolidays_(ss) {
  return readSheetObjects_(ss, 'BLW Calendar').map(r => ({
    id: r['Holiday ID'], date: fmtIso_(r['Date']), day: r['Day'], name: r['Holiday Name'], type: r['Type'],
    office: String(r['Office Staff']) === 'Yes', workshop: String(r['Workshop Staff']) === 'Yes', line: String(r['Line Staff']) === 'Yes',
    year: String(r['Year'] || '2027'), notes: r['Notes'] || ''
  }));
}

function readNitya_(ss) {
  return readSheetObjects_(ss, 'Nitya').map(r => ({
    id: r['Nitya ID'], entryType: r['Entry Type'], title: r['Title'], subject: r['Subject / Category'],
    date: fmtIso_(r['Date / Due Date']), time: r['Time'], priority: r['Priority'], status: r['Status'] || 'Pending',
    location: r['Location / School'], source: r['Source / Channel'], notes: r['Notes'] || ''
  }));
}

function fmtIso_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
