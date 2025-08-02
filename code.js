// CONFIG
const CONFIG = {
  CALENDAR_NAME: 'Контент-план',
  EVENT_ID_COLUMN: '__eventId',
  HEADERS_REQUIRED: ['Дата', 'Час', 'Платформа', 'Допис', 'Картинка', 'Примітка', 'срочність'],
  EVENT_DURATION_MS: 2 * 60 * 60 * 1000  // 2 hours
};

/**
 * MAIN entry: auto trigger on change
 */
function onChange(e) {
  syncSheetToCalendar();
}

/**
 * Completely clears calendar and eventId column, then runs synchronization
 * (creates events anew for all rows)
 */
function resetAndRebuild() {
  const sheet    = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const calendar = getCalendar(CONFIG.CALENDAR_NAME);

  clearAllCalendarEvents(calendar);
  clearEventIdColumn(sheet);
  syncSheetToCalendar();
}

/**
 * Synchronizes current table state with calendar:
 * creates/updates events for each row
 */
function syncSheetToCalendar() {
  const sheet    = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const calendar = getCalendar(CONFIG.CALENDAR_NAME);
  const { headers, data } = readTable(sheet);

  data.forEach((row, idx) => {
    const rowNum = idx + 2;
    try {
      const rawId = (row[CONFIG.EVENT_ID_COLUMN] || '').toString().trim();
      
      // REQUIRED VALUES (must be present):
      // row['Дата'] - Date for the event
      // row['Час'] - Time for the event  
      // row['Допис'] - Post content (used in title)
      // row['срочність'] - Urgency level (used at start of title)
      
      // OPTIONAL VALUES:
      // row['Платформа'] - Platform name (used in title)
      // row['Примітка'] - Notes (used in description)
      // row['Картинка'] - Image info (used in description)
      // row[CONFIG.EVENT_ID_COLUMN] - Hidden eventId for tracking
      
      if (!row['Дата'] || !row['Час'] || !row['Допис'] || !row['срочність']) {
        const missing = [];
        if (!row['Дата']) missing.push('Дата');
        if (!row['Час']) missing.push('Час');
        if (!row['Допис']) missing.push('Допис');
        if (!row['срочність']) missing.push('срочність');
        Logger.log(`Skipping row ${rowNum} - missing required fields: ${missing.join(', ')}`);
        return;
      }

      const startTime   = parseDateTime(row['Дата'], row['Час']);
      const endTime     = new Date(startTime.getTime() + CONFIG.EVENT_DURATION_MS);
      const urgency     = (row['срочність'] || '').toString().trim();
      const title       = `${urgency} [${row['Платформа']}] ${row['Допис']}`;
      const description = `Примітка: ${row['Примітка']}\nКартинка: ${row['Картинка']}`;

      let event;
      if (rawId) {
        event = calendar.getEventById(rawId);
        if (event) {
          updateEvent(event, title, description, startTime, endTime);
        } else {
          Logger.log(`Event not found, recreating row ${rowNum}`);
          event = createEvent(calendar, title, description, startTime, endTime);
          writeBackEventId(sheet, rowNum, event.getId());
        }
      } else {
        event = createEvent(calendar, title, description, startTime, endTime);
        writeBackEventId(sheet, rowNum, event.getId());
      }
    } catch (err) {
      Logger.log(`Error in row ${rowNum}: ${err}`);
    }
  });
}

/**
 * Deletes all events in calendar
 */
function clearAllCalendarEvents() {
  const calendar = getCalendar(CONFIG.CALENDAR_NAME);
  const from = new Date(1970, 0, 1);
  const to   = new Date(new Date().getFullYear() + 10, 11, 31);
  const events = calendar.getEvents(from, to);
  
  Logger.log(`Deleting ${events.length} events from ${from.toDateString()} to ${to.toDateString()}`);
  events.forEach(evt => evt.deleteEvent());
}

/**
 * Clears entire __eventId column in table
 */
function clearEventIdColumn(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const colIndex = headers.indexOf(CONFIG.EVENT_ID_COLUMN) + 1;
  if (colIndex > 0) {
    const lastRow = sheet.getLastRow();
    sheet.getRange(2, colIndex, lastRow - 1).clearContent();
  }
}

/**
 * Creates new event with all reminders
 */
function createEvent(calendar, title, description, startTime, endTime) {
  const event = calendar.createEvent(title, startTime, endTime, { description });
  setReminders(event);
  return event;
}

/**
 * Updates properties of existing event
 */
function updateEvent(event, title, description, startTime, endTime) {
  event.setTitle(title)
       .setDescription(description)
       .setTime(startTime, endTime);
  event.removeAllReminders();
  setReminders(event);
}

/**
 * Adds three popup reminders: 3h, 1d, 3d before
 */
function setReminders(event) {
  event.addPopupReminder(180);   // 3 hours before
  event.addPopupReminder(1440);  // 1 day before
  event.addPopupReminder(4320);  // 3 days before
}

/**
 * Returns calendar by name, creates new one if not found
 */
function getCalendar(name) {
  const cals = CalendarApp.getCalendarsByName(name);
  return cals.length ? cals[0] : CalendarApp.createCalendar(name);
}

/**
 * Reads headers and table data into array of objects
 */
function readTable(sheet) {
  const values  = sheet.getDataRange().getValues();
  let headers   = values[0];
  if (headers.indexOf(CONFIG.EVENT_ID_COLUMN) === -1) {
    sheet.getRange(1, headers.length + 1).setValue(CONFIG.EVENT_ID_COLUMN);
    headers.push(CONFIG.EVENT_ID_COLUMN);
  }
  const dataRows = values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
  return { headers, data: dataRows };
}

/**
 * Flexibly parses date+time from string or Date object
 * – for Date-objects of time uses getUTCHours()/getUTCMinutes()
 */
function parseDateTime(dateInput, timeInput) {
  // --- Date processing ---
  let dateObj;
  if (dateInput instanceof Date) {
    dateObj = new Date(dateInput);
  } else {
    dateObj = new Date(dateInput);
    if (isNaN(dateObj)) throw new Error(`Invalid date: ${dateInput}`);
  }

  // --- Time processing ---
  let hours, minutes;
  if (timeInput instanceof Date) {
    // take the time from UTC to display exactly what we see in the cell
    hours   = timeInput.getUTCHours();
    minutes = timeInput.getUTCMinutes();
  } else if (typeof timeInput === 'string') {
    const parts = timeInput.split(':');
    if (parts.length < 2) throw new Error(`Time not in HH:MM: "${timeInput}"`);
    hours   = Number(parts[0]);
    minutes = Number(parts[1]);
    if (isNaN(hours) || isNaN(minutes)) throw new Error(`Invalid time: "${timeInput}"`);
  } else {
    throw new Error(`Unsupported time type: ${typeof timeInput}`);
  }

  // set the hours/minutes in the date object
  dateObj.setHours(hours, minutes, 0, 0);
  return dateObj;
}


/**
 * Writes back eventId to hidden column
 */
function writeBackEventId(sheet, rowNum, eventId) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let col = headers.indexOf(CONFIG.EVENT_ID_COLUMN) + 1;
  if (!col) {
    col = headers.length + 1;
    sheet.getRange(1, col).setValue(CONFIG.EVENT_ID_COLUMN);
  }
  sheet.getRange(rowNum, col).setValue(eventId);
}
