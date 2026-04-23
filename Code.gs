function rebuildReservationsSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const responsesSheet = ss.getSheetByName('Form Responses 1');
  const futureSheet = getOrCreateSheet_(ss, 'Future Reservations');
  const scheduleSheet = ss.getSheetByName('Reservation Schedule');

  if (!responsesSheet) {
    throw new Error("Could not find sheet 'Form Responses 1'.");
  }
  if (!scheduleSheet) {
    throw new Error("Could not find sheet 'Reservation Schedule'.");
  }

  // CHANGE THESE ONLY IF YOUR FORM HEADERS CHANGE
  const NAME_HEADER = 'Enter your name below';
  const DATE_HEADER = 'Select a date';
  const TIME_HEADER = 'Select a time';
  const COURT_HEADER = 'Select a court';

  const values = responsesSheet.getDataRange().getValues();
  if (values.length < 2) {
    writeFutureReservations_(futureSheet, []);
    clearScheduleNames_(scheduleSheet);
    return;
  }

  const headers = values[0].map(h => String(h).trim());
  const rows = values.slice(1);

  const timestampCol = findColumnIndex_(headers, 'Timestamp');
  const nameCol = findColumnIndex_(headers, NAME_HEADER);
  const dateCol = findColumnIndex_(headers, DATE_HEADER);
  const timeCol = findColumnIndex_(headers, TIME_HEADER);
  const courtCol = findColumnIndex_(headers, COURT_HEADER);

  if (timestampCol === -1) throw new Error("Could not find a 'Timestamp' column.");
  if (nameCol === -1) throw new Error(`Could not find a '${NAME_HEADER}' column.`);
  if (dateCol === -1) throw new Error(`Could not find a '${DATE_HEADER}' column.`);
  if (timeCol === -1) throw new Error(`Could not find a '${TIME_HEADER}' column.`);
  if (courtCol === -1) throw new Error(`Could not find a '${COURT_HEADER}' column.`);

  const reservations = rows
    .map((row, index) => {
      return {
        sourceRow: index + 2,
        timestamp: toDate_(row[timestampCol]),
        name: String(row[nameCol] || '').trim(),
        date: toDateOnly_(row[dateCol]),
        time: toTimeFraction_(row[timeCol]),
        court: String(row[courtCol] || '').trim(),
        status: '',
        reason: ''
      };
    })
    .filter(r => r.name && r.date && r.time !== null && r.court);

  reservations.sort((a, b) => {
    const at = a.timestamp ? a.timestamp.getTime() : 0;
    const bt = b.timestamp ? b.timestamp.getTime() : 0;
    return at - bt;
  });

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const maxAllowedDate = new Date(today);
  maxAllowedDate.setMonth(maxAllowedDate.getMonth() + 1);
  maxAllowedDate.setHours(0, 0, 0, 0);

  const approvedSlots = {
    tennis: new Set(),
    pbNorth: new Set(),
    pbSouth: new Set()
  };

  const output = [];

  for (const r of reservations) {
    if (r.date < today) {
      continue;
    }

    const weekday = r.date.getDay();
    const slotKey = makeSlotKey_(r.date, r.time);

    if (weekday === 0) {
      r.status = 'Rejected';
      r.reason = 'Sunday reservations are not allowed';
      output.push(r);
      continue;
    }

    if (r.date > maxAllowedDate) {
      r.status = 'Rejected';
      r.reason = 'Reservations cannot be made more than 1 month in advance';
      output.push(r);
      continue;
    }

    if (!isAllowedCourt_(r.court)) {
      r.status = 'Rejected';
      r.reason = `Unrecognized court name: ${r.court}`;
      output.push(r);
      continue;
    }

    let conflict = false;
    let reason = '';

    if (r.court === 'Tennis Court') {
      if (
        approvedSlots.tennis.has(slotKey) ||
        approvedSlots.pbNorth.has(slotKey) ||
        approvedSlots.pbSouth.has(slotKey)
      ) {
        conflict = true;
        reason = approvedSlots.tennis.has(slotKey)
          ? 'Tennis Court already reserved'
          : 'Pickleball reservation already exists at this time';
      }
    } else if (r.court === 'Pickleball North') {
      if (approvedSlots.pbNorth.has(slotKey)) {
        conflict = true;
        reason = 'Pickleball North already reserved';
      } else if (approvedSlots.tennis.has(slotKey)) {
        conflict = true;
        reason = 'Tennis Court already reserved at this time';
      }
    } else if (r.court === 'Pickleball South') {
      if (approvedSlots.pbSouth.has(slotKey)) {
        conflict = true;
        reason = 'Pickleball South already reserved';
      } else if (approvedSlots.tennis.has(slotKey)) {
        conflict = true;
        reason = 'Tennis Court already reserved at this time';
      }
    }

    if (conflict) {
      r.status = 'Rejected';
      r.reason = reason;
      output.push(r);
      continue;
    }

    r.status = 'Approved';
    r.reason = '';
    output.push(r);

    if (r.court === 'Tennis Court') {
      approvedSlots.tennis.add(slotKey);
    } else if (r.court === 'Pickleball North') {
      approvedSlots.pbNorth.add(slotKey);
    } else if (r.court === 'Pickleball South') {
      approvedSlots.pbSouth.add(slotKey);
    }
  }

  writeFutureReservations_(futureSheet, output);
  populateReservationScheduleFromFuture_(futureSheet, scheduleSheet);
}

function writeFutureReservations_(sheet, reservations) {
  sheet.clearContents();

  const header = [[
    'Timestamp',
    'Name',
    'Date',
    'Time',
    'Court',
    'Status',
    'Reason'
  ]];
  sheet.getRange(1, 1, 1, header[0].length).setValues(header);

  if (reservations.length === 0) {
    return;
  }

  const rows = reservations.map(r => [
    r.timestamp,
    r.name,
    r.date,
    r.time,
    r.court,
    r.status,
    r.reason
  ]);

  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);

  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('m/d/yyyy h:mm:ss AM/PM');
  sheet.getRange(2, 3, rows.length, 1).setNumberFormat('m/d/yyyy');
  sheet.getRange(2, 4, rows.length, 1).setNumberFormat('h AM/PM');

  // Sort only by Timestamp
  sheet.getRange(2, 1, rows.length, rows[0].length).sort([
    { column: 1, ascending: false }
  ]);
}

function populateReservationScheduleFromFuture_(futureSheet, scheduleSheet) {
  clearScheduleNames_(scheduleSheet);

  const futureValues = futureSheet.getDataRange().getValues();
  if (futureValues.length < 2) return;

  // Future Reservations columns:
  // A Timestamp
  // B Name
  // C Date
  // D Time
  // E Court
  // F Status
  // G Reason

  const futureRows = futureValues.slice(1).filter(row =>
    row[1] && row[2] && row[3] !== '' && row[4] && row[5] === 'Approved'
  );

  if (futureRows.length === 0) return;

  const lastRow = scheduleSheet.getLastRow();
  if (lastRow < 2) return;

  // Reservation Schedule columns:
  // A Date
  // B Time
  // C Tennis Court
  // D Pickleball North
  // E Pickleball South
  const scheduleValues = scheduleSheet.getRange(2, 1, lastRow - 1, 5).getValues();

  const rowMap = new Map();
  for (let i = 0; i < scheduleValues.length; i++) {
    const date = toDateOnly_(scheduleValues[i][0]);
    const time = toTimeFraction_(scheduleValues[i][1]);

    if (!date || time === null) continue;

    const key = makeSlotKey_(date, time);
    rowMap.set(key, i + 2);
  }

  for (const row of futureRows) {
    const name = String(row[1] || '').trim();
    const date = toDateOnly_(row[2]);
    const time = toTimeFraction_(row[3]);
    const court = String(row[4] || '').trim();

    if (!name || !date || time === null || !court) continue;

    const key = makeSlotKey_(date, time);
    const rowNumber = rowMap.get(key);
    if (!rowNumber) continue;

    let col = null;
    if (court === 'Tennis Court') col = 3;
    if (court === 'Pickleball North') col = 4;
    if (court === 'Pickleball South') col = 5;
    if (!col) continue;

    scheduleSheet.getRange(rowNumber, col).setValue(name);
  }
}

function clearScheduleNames_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  sheet.getRange(2, 3, lastRow - 1, 3).clearContent();
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function isAllowedCourt_(court) {
  return [
    'Tennis Court',
    'Pickleball North',
    'Pickleball South'
  ].includes(court);
}

function makeSlotKey_(dateObj, timeFraction) {
  const d = new Date(dateObj);
  d.setHours(0, 0, 0, 0);
  return `${d.getTime()}|${timeFraction}`;
}

function toDate_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return value;
  }
  const d = new Date(value);
  return isNaN(d) ? null : d;
}

function toDateOnly_(value) {
  const d = toDate_(value);
  if (!d) return null;
  d.setHours(0, 0, 0, 0);
  return d;
}

function toTimeFraction_(value) {
  if (value === '' || value === null || value === undefined) return null;

  // If Sheets already gave us a numeric time value
  if (typeof value === 'number') {
    return value % 1;
  }

  // If Sheets gave us a Date object
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return (value.getHours() * 3600 + value.getMinutes() * 60 + value.getSeconds()) / 86400;
  }

  // If it's text like "1 PM", "12 PM", "8 AM", "1:30 PM"
  const str = String(value).trim().toUpperCase();
  const match = str.match(/^(\d{1,2})(?::(\d{2}))?\s*(AM|PM)$/);

  if (!match) return null;

  let hour = parseInt(match[1], 10);
  const minute = match[2] ? parseInt(match[2], 10) : 0;
  const meridiem = match[3];

  if (hour < 1 || hour > 12 || minute < 0 || minute > 59) return null;

  if (meridiem === 'AM') {
    if (hour === 12) hour = 0;
  } else if (meridiem === 'PM') {
    if (hour !== 12) hour += 12;
  }

  return (hour * 3600 + minute * 60) / 86400;
}

function timeFromFraction_(fraction) {
  return new Date(Math.round(fraction * 24 * 60 * 60 * 1000));
}

function findColumnIndex_(headers, target) {
  return headers.findIndex(h => String(h).trim() === target);
}