// BLW Calendar & Readiness Hub — Google Apps Script (Server-Filtered Sync)
// Deploy as Web App: Execute as "Me", Who has access: "Anyone"
const SHEET_ID = '1emCacLuFymUSfjpmC4-b7k4Vj-PxmD2huW3qHbwfo8A';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  ensureTrainJourneyColumns_(ss);
  const uname = String((e && e.parameter && e.parameter.username) || '').trim().toLowerCase();
  const pin = String((e && e.parameter && e.parameter.pin) || '').trim();
  const users = readUsers_(ss);
  const me = users.find(u => u.active && u.username.toLowerCase() === uname && String(u.pin) === pin);
  if (!me) return jsonOut_({ error: 'Unauthorized' });

  const isAdmin = me.role === 'Admin';
  const can = k => isAdmin || ['View', 'Edit'].indexOf((me.access && me.access[k]) || (me.customAccess && me.customAccess[k]) || 'None') >= 0;
  const modules = readModules_(ss);
  const allChecklists = readSheetObjects_(ss, 'Action Checklists').map(r => ({
    id: r['Task ID'], parentModule: r['Parent Module'], parentId: r['Parent ID'],
    parentTitle: r['Parent Title'], taskText: r['Task Text'], assignedTo: r['Assigned To'],
    dueDate: fmtIso_(r['Due Date']), status: r['Status'] || 'Pending', notes: r['Notes'] || ''
  }));
  const allSchedules = readSchedules_(ss);

  const protocolRows = can('protocol') ? readProtocol_(ss) : [];
  const payload = {
    gasVersion: 'v9',
    users: isAdmin ? users : [me],
    modules: modules,
    staff: can('staff') ? readStaff_(ss) : [],
    meetings: can('meetings') ? readMeetings_(ss) : [],
    protocol: protocolRows,
    eqRequests: can('eq') ? readEqRequests_(ss) : [],
    trains: can('trains') ? readTrains_(ss) : [],
    rooms: can('protocol') ? readLinkedRooms_(ss, protocolRows) : [],
    blwHolidays: can('blw_calendar') ? readBlwHolidays_(ss) : [],
    nitya: can('nitya') ? readNitya_(ss) : [],
    checklists: allChecklists.filter(t => can(t.parentModule)),
    schedules: allSchedules.filter(s => can(s.parentModule)),
    customData: {}
  };

  modules.forEach(m => {
    if (['staff', 'meetings', 'protocol', 'blw_calendar', 'nitya', 'eq', 'trains'].indexOf(m.key) === -1 && can(m.key)) {
      payload.customData[m.key] = readSheetObjects_(ss, m.sheetName).map(r => ({
        id: r['ID'] || '',
        title: r['Title'] || '',
        date: fmtIso_(r['Date']),
        endDate: fmtIso_(r['End Date']),
        startTime: fmtTime_(r['Start Time']),
        endTime: fmtTime_(r['End Time']),
        venue: r['Venue / Location'] || '',
        tag: r['Category / Tag'] || '',
        status: r['Status'] || '',
        notes: r['Notes'] || ''
      }));
    }
  });
  return jsonOut_(payload);
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const users = readUsers_(ss);
    const auth = body.auth || {};
    const me = users.find(u => u.active && u.username.toLowerCase() === String(auth.username || '').toLowerCase() && String(u.pin) === String(auth.pin || ''));
    if (!me) return jsonOut_({ ok: false, error: 'Unauthorized' });

    if (body.action === 'pingWrite') {
      return jsonOut_({ ok: true, gasVersion: 'v9', sheet: ss.getName() });
    } else if (body.action === 'upsertChecklist') {
      const sh = ss.getSheetByName('Action Checklists');
      const t = body.task;
      upsertById_(sh, 1, t.id, [t.id, t.parentModule, t.parentId, t.parentTitle, t.taskText, t.assignedTo, t.dueDate, t.status, t.notes]);
    } else if (body.action === 'deleteChecklist') {
      deleteById_(ss.getSheetByName('Action Checklists'), 1, body.taskId);
    } else if (body.action === 'upsertSchedule') {
      const sh = ss.getSheetByName('Event Schedules');
      if (sh) {
        const s = body.item;
        upsertById_(sh, 1, s.id, [s.id, s.parentModule, s.parentId, s.parentTitle, s.seq, "'" + (s.startTime || ''), "'" + (s.endTime || ''), s.activity, s.speaker, s.notes]);
      }
    } else if (body.action === 'deleteSchedule') {
      deleteById_(ss.getSheetByName('Event Schedules'), 1, body.scheduleId);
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
      upsertById_(sh, 1, m.key, [m.key, m.label, m.sheetName, m.icon || 'folder', m.active ? 'Yes' : 'No', m.desc || '', m.persistent ? 'Yes' : 'No']);
      if (!ss.getSheetByName(m.sheetName)) {
        const ns = ss.insertSheet(m.sheetName);
        ns.appendRow(['ID', 'Title', 'Date', 'End Date', 'Start Time', 'End Time', 'Venue / Location', 'Category / Tag', 'Status', 'Notes']);
        ns.setFrozenRows(1);
      }
    } else if (body.action === 'addRecord') {
      appendModuleRecord_(ss, body.module, body.record);
    } else if (body.action === 'updateRecord') {
      upsertModuleRecord_(ss, body.module, body.record);
    } else if (body.action === 'moveRecord') {
      moveModuleRecord_(ss, body.fromModule, body.fromId, body.toModule, body.record);
    } else {
      return jsonOut_({ ok: false, error: 'Unknown action: ' + body.action });
    }
    return jsonOut_({ ok: true, gasVersion: 'v9', action: body.action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function getModuleSheet_(ss, mod, createIfMissing) {
  const coreMap = { staff: 'Staff Leave & Duty', meetings: 'Meetings & Events', protocol: 'Protocol Requests', eq: 'EQ Requests', trains: 'Trains Database', nitya: 'Nitya' };
  if (coreMap[mod]) return ss.getSheetByName(coreMap[mod]);
  const m = readModules_(ss).find(x => x.key === mod);
  if (!m) return null;
  let sh = ss.getSheetByName(m.sheetName);
  if (!sh && createIfMissing) {
    sh = ss.insertSheet(m.sheetName);
    sh.appendRow(['ID', 'Title', 'Date', 'End Date', 'Start Time', 'End Time', 'Venue / Location', 'Category / Tag', 'Status', 'Notes']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function ensureTrainJourneyColumns_(ss) {
  const additions = {
    'Staff Leave & Duty': ['Journey From', 'Journey To'],
    'Meetings & Events': ['Journey From', 'Journey To'],
    'Protocol Requests': ['Journey From', 'Journey To'],
    'Trains Database': ['Intermediate Stops']
  };
  Object.keys(additions).forEach(tab => {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const lastCol = sh.getLastColumn();
    const headers = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim()) : [];
    additions[tab].forEach(colName => {
      if (headers.indexOf(colName) === -1) {
        sh.getRange(1, headers.length + 1).setValue(colName);
        headers.push(colName);
      }
    });
  });
}

function recordToRow_(mod, r) {
  if (mod === 'staff') return [r.id || '', r.staffName || '', r.designation || '', r.category || '', r.subtype || '', r.dateFrom || '', r.dateTo || '', r.durationDays || 1, r.gmInformed || '', r.status || '', r.substitute || '', r.receivedAt || '', r.source || '', r.remarks || '', r.journeyFrom || '', r.journeyTo || ''];
  if (mod === 'meetings') return [r.id || '', r.type || '', r.title || '', r.date || '', "'" + (r.startTime || ''), "'" + (r.endTime || ''), r.venue || '', r.organizer || '', r.vip || '', r.attendees || '', r.agenda || '', r.status || '', r.source || '', r.remarks || '', r.journeyFrom || '', r.journeyTo || ''];
  if (mod === 'protocol') return [r.id || '', r.category || '', r.eventDate || '', "'" + (r.startTime || ''), "'" + (r.endTime || ''), r.location || '', r.visitors || '', r.totalPersons || 1, r.applicant || '', r.applicantDesig || '', r.applicantMobile || '', r.email || '', r.roomRequired || '', r.linkedRoom || '', r.status || '', r.assignedTo || '', r.receivedAt || '', r.source || '', r.remarks || '', r.journeyFrom || '', r.journeyTo || ''];
  if (mod === 'eq') return [r.id || '', "'" + (r.pnr || ''), "'" + (r.trainNo || ''), r.trainName || '', r.doj || '', r.travelClass || '', r.fromStation || '', r.toStation || '', r.passengers || '', r.totalPax || 1, "'" + (r.mobile || ''), r.referringOfficer || '', r.authority || '', r.diaryNo || '', r.dutyType || 'On Duty', r.status || 'Pending', r.remarks || ''];
  if (mod === 'trains') return ["'" + String(r.trainNo || r.id || '').replace(/\D/g, ''), r.trainName || '', r.fromStation || '', "'" + (r.startTime || ''), r.toStation || '', "'" + (r.endTime || ''), r.runsThroughBsb || 'Yes', r.bsbStation || '', "'" + (r.bsbArr || ''), "'" + (r.bsbDep || ''), "'" + (r.bsbPlatform || ''), r.daysOfRun || '', r.notes || '', r.intermediateStops || ''];
  if (mod === 'nitya') return [r.id || '', r.entryType || '', r.title || '', r.subject || '', r.date || '', "'" + (r.time || ''), r.priority || 'Normal', r.status || 'Pending', r.location || '', r.source || '', r.notes || ''];
  return [r.id || '', r.title || '', r.date || '', r.endDate || '', "'" + (r.startTime || ''), "'" + (r.endTime || ''), r.venue || '', r.tag || '', r.status || '', r.notes || ''];
}

function appendModuleRecord_(ss, mod, r) {
  const sh = getModuleSheet_(ss, mod, true);
  if (sh) sh.appendRow(recordToRow_(mod, r));
}

function upsertModuleRecord_(ss, mod, r) {
  const sh = getModuleSheet_(ss, mod, true);
  const keyVal = mod === 'trains' ? (r.trainNo || r.id) : r.id;
  if (sh) upsertById_(sh, 1, keyVal, recordToRow_(mod, r));
}

function moveModuleRecord_(ss, fromMod, fromId, toMod, newRec) {
  const fromSh = getModuleSheet_(ss, fromMod, false);
  if (fromSh) deleteById_(fromSh, 1, fromId);
  appendModuleRecord_(ss, toMod, newRec);
  const newTitle = newRec.title || newRec.location || '';
  ['Action Checklists', 'Event Schedules'].forEach(tab => {
    const sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][1]) === String(fromMod) && String(vals[i][2]) === String(fromId)) {
        sh.getRange(i + 1, 2, 1, 3).setValues([[toMod, newRec.id, newTitle]]);
      }
    }
  });
}

function upsertById_(sh, idCol, idVal, rowArr) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][idCol - 1]) === String(idVal)) { sh.getRange(i + 1, 1, 1, rowArr.length).setValues([rowArr]); return; }
  }
  sh.appendRow(rowArr);
}

function deleteById_(sh, idCol, idVal) {
  if (!sh) return;
  const vals = sh.getDataRange().getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][idCol - 1]) === String(idVal)) { sh.deleteRow(i + 1); return; }
  }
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
    icon: r['Icon'] || 'folder', active: String(r['Active']) === 'Yes', desc: r['Description'] || '',
    persistent: String(r['Persistent'] || '').toLowerCase() === 'yes'
  }));
}

function readStaff_(ss) {
  return readSheetObjects_(ss, 'Staff Leave & Duty').map(r => ({
    id: r['Staff Log ID'], staffName: r['Staff Name'], designation: r['Designation'], category: r['Category'],
    subtype: r['Leave / Duty Subtype'], dateFrom: fmtIso_(r['Date From']), dateTo: fmtIso_(r['Date To']),
    durationDays: Number(r['Duration (Days)'] || 1), gmInformed: r['GM Informed'], status: r['Status'],
    substitute: r['Substitute / Look-After'], receivedAt: r['Request Received At'], source: r['Source / Channel'], remarks: r['Remarks'],
    journeyFrom: String(r['Journey From'] || ''), journeyTo: String(r['Journey To'] || '')
  }));
}

function readMeetings_(ss) {
  return readSheetObjects_(ss, 'Meetings & Events').map(r => ({
    id: r['Event ID'], type: r['Type'], title: r['Title'], date: fmtIso_(r['Date']),
    startTime: fmtTime_(r['Start Time']), endTime: fmtTime_(r['End Time']),
    venue: r['Venue / Room'], organizer: r['Organizer / Host'],
    attendees: r['Target Attendees / Audience'] || '', vip: r['VIP / Chief Guest'] || '',
    linkedRoom: r['Linked Room / Protocol Ref'] || '',
    status: r['Status'], source: r['Source / Channel'], remarks: r['Remarks / Agenda / Dress Code'],
    journeyFrom: String(r['Journey From'] || ''), journeyTo: String(r['Journey To'] || '')
  }));
}

function readProtocol_(ss) {
  return readSheetObjects_(ss, 'Protocol Requests').map(r => ({
    id: r['Protocol ID'], category: r['Category'], eventDate: fmtIso_(r['Event Date']),
    startTime: fmtTime_(r['Start Time']), endTime: fmtTime_(r['End Time']),
    location: r['Location / Venue / Temple'], visitors: r['Visitor / Devotee Names'], totalPersons: Number(r['Total Persons'] || 1),
    applicant: r['Applicant / Referring Officer'] || '', assignedStaff: r['Assigned Staff / Nodal Officer'] || '',
    linkedRoom: r['Linked Room / OGH Ref'], status: r['Status'], source: r['Source / Channel'], remarks: r['Remarks / Itinerary Details'],
    journeyFrom: String(r['Journey From'] || ''), journeyTo: String(r['Journey To'] || '')
  }));
}

function readEqRequests_(ss) {
  return readSheetObjects_(ss, 'EQ Requests').map(r => ({
    id: String(r['EQ ID'] || ''), pnr: String(r['PNR'] || ''), trainNo: String(r['Train No.'] || ''),
    trainName: String(r['Train Name'] || ''), doj: fmtIso_(r['Date of Journey']),
    travelClass: String(r['Class'] || ''), fromStation: String(r['From Station'] || ''),
    toStation: String(r['To Station'] || ''), passengers: String(r['Passenger Name(s)'] || ''),
    totalPax: Number(r['Total Pax'] || 1), mobile: String(r['Mobile'] || ''),
    referringOfficer: String(r['Referring Officer / Quota'] || ''), authority: String(r['Addressed Authority'] || ''),
    diaryNo: String(r['Diary No.'] || ''), dutyType: String(r['On Duty / Personal'] || 'On Duty'),
    status: String(r['Status'] || 'Pending'), remarks: String(r['Remarks'] || '')
  })).filter(x => x.id || x.pnr);
}

function readTrains_(ss) {
  return readSheetObjects_(ss, 'Trains Database').map(r => {
    const cleanNo = String(r['Train No.'] || '').replace(/\D/g, '');
    return {
      id: cleanNo, trainNo: cleanNo, trainName: String(r['Train Name'] || ''),
      fromStation: String(r['From Station'] || ''), startTime: fmtTime_(r['Start Time']),
      toStation: String(r['To Station'] || ''), endTime: fmtTime_(r['End Time']),
      runsThroughBsb: String(r['Runs Through BSB/BNRS'] || 'Yes'), bsbStation: String(r['BSB/BNRS Station'] || ''),
      bsbArr: fmtTime_(r['BSB/BNRS Arrival']), bsbDep: fmtTime_(r['BSB/BNRS Departure']),
      bsbPlatform: String(r['BSB/BNRS Platform'] || ''), daysOfRun: String(r['Days of Run'] || ''),
      notes: String(r['Notes'] || ''),
      intermediateStops: String(r['Intermediate Stops'] || '')
    };
  }).filter(x => x.trainNo);
}

function extractRoomTokens_(str) {
  const m = String(str || '').toUpperCase().match(/(?:OGH|ORH)[-s]?d+[A-Z]?/g);
  return m ? Array.from(new Set(m.map(x => x.replace(/s+/g, '-')))) : [];
}

function normNameTokens_(str) {
  const stop = { shri: 1, smt: 1, mr: 1, mrs: 1, ms: 1, dr: 1, col: 1, retd: 1, rtd: 1, family: 1, and: 1, ex: 1, ias: 1, irs: 1, irts: 1, irsee: 1, irsme: 1, irss: 1, gm: 1, blw: 1, cmd: 1, officer: 1 };
  return String(str || '').toLowerCase().replace(/[^a-zs]/g, ' ').split(/s+/).filter(w => w.length >= 3 && !stop[w]);
}

function readLinkedRooms_(ss, protocolRows) {
  if (!protocolRows || !protocolRows.length) return [];
  const protMeta = protocolRows.map(p => ({
    id: p.id,
    eventDate: p.eventDate || '',
    roomTokens: extractRoomTokens_(p.linkedRoom),
    nameTokens: normNameTokens_((p.visitors || '') + ' ' + (p.linkedRoom || ''))
  })).filter(pm => pm.roomTokens.length || pm.nameTokens.length >= 2);
  if (!protMeta.length) return [];

  const matched = [];
  const seen = {};

  function matchBooking(roomId, building, guest, fromIso, toIso, status, ref, source) {
    const bRoomTokens = extractRoomTokens_(roomId);
    const bNameTokens = normNameTokens_(guest);
    const hitProtIds = [];
    protMeta.forEach(pm => {
      const roomHit = pm.roomTokens.length && bRoomTokens.some(t => pm.roomTokens.indexOf(t) >= 0);
      let nameHit = false;
      if (!roomHit && pm.nameTokens.length >= 2 && bNameTokens.length >= 2) {
        const common = pm.nameTokens.filter(w => bNameTokens.indexOf(w) >= 0);
        if (common.length >= 2) {
          if (!pm.eventDate || !fromIso) {
            nameHit = true;
          } else {
            const dEvt = new Date(pm.eventDate + 'T00:00:00').getTime();
            const dFrom = new Date(fromIso + 'T00:00:00').getTime() - 2 * 86400000;
            const dTo = new Date((toIso || fromIso) + 'T00:00:00').getTime() + 2 * 86400000;
            if (!isNaN(dEvt) && !isNaN(dFrom) && !isNaN(dTo) && dEvt >= dFrom && dEvt <= dTo) nameHit = true;
          }
        }
      }
      if (roomHit || nameHit) hitProtIds.push(pm.id);
    });
    if (!hitProtIds.length) return;
    const dedupKey = [roomId, guest, fromIso, toIso].join('|').toLowerCase();
    if (seen[dedupKey]) return;
    seen[dedupKey] = true;
    matched.push({
      id: roomId || (building || 'OGH'),
      building: building || (String(roomId || '').toUpperCase().indexOf('ORH') >= 0 ? 'ORH' : 'OGH'),
      guest: guest || '',
      from: fromIso || '',
      to: toIso || '',
      status: status || 'Booked',
      ref: ref || '',
      source: source,
      protocolIds: hitProtIds
    });
  }

  readSheetObjects_(ss, 'Sheet1').forEach(r => {
    const status = String(r['Status'] || '').trim();
    if (/cancel|reject/i.test(status)) return;
    const roomId = String(r['Allotted Rooms'] || '').trim();
    const guest = String(r['Name of Guest'] || '').trim();
    if (!roomId && !guest) return;
    matchBooking(
      roomId || String(r['OGH / ORH'] || 'OGH').trim(),
      String(r['OGH / ORH'] || 'OGH').trim(),
      guest,
      fmtIso_(r['Date From']),
      fmtIso_(r['Date To']),
      status || 'Booked',
      String(r['Referring Officer'] || '').trim(),
      'OGH/ORH Sheet1'
    );
  });

  readSheetObjects_(ss, 'PRAVAS').forEach(r => {
    const status = String(r['Booking Status'] || r['Room Status'] || '').trim();
    if (/cancel|reject/i.test(status)) return;
    const roomId = String(r['App Room ID'] || r['PRAVAS Room Number'] || '').trim();
    const guest = [r['Name of Officer'], r['Designation of Officer'], r['Zone of Officer']].filter(Boolean).join(' • ');
    if (!roomId && !guest) return;
    matchBooking(
      roomId || 'ORH',
      String(r['App Building'] || 'ORH').trim(),
      guest,
      fmtIso_(r['Date From']),
      fmtIso_(r['Date To']),
      status || 'BOOKED',
      r['Reference ID'] ? ('PRAVAS: ' + r['Reference ID']) : 'PRAVAS',
      'PRAVAS'
    );
  });

  return matched;
}

function readSchedules_(ss) {
  return readSheetObjects_(ss, 'Event Schedules').map(r => ({
    id: r['Schedule ID'], parentModule: r['Parent Module'], parentId: r['Parent ID'], parentTitle: r['Parent Title'],
    seq: Number(r['Seq'] || 0), startTime: fmtTime_(r['Start Time']), endTime: fmtTime_(r['End Time']),
    activity: r['Activity / Item'] || '', speaker: r['Speaker / Lead'] || '', notes: r['Notes'] || ''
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
    date: fmtIso_(r['Date / Due Date']), time: fmtTime_(r['Time']), priority: r['Priority'], status: r['Status'] || 'Pending',
    location: r['Location / School'], source: r['Source / Channel'], notes: r['Notes'] || ''
  }));
}

function fmtIso_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

function fmtTime_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  return String(v).trim();
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}