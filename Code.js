/*****************************************************************
 * PROJECT:
 * Research Methodology Course
 * Programme Category & Class Schedule
 *
 * ORGANISATION:
 * Example Graduate School
 * Example University
 *
 * VERSION:
 * 1.0
 *
 * LAST UPDATED:
 * 15 July 2026
 *****************************************************************/


/*===============================================================
  1. WEB APPLICATION AND PAGE ROUTING
===============================================================*/

/**
 * Opens the appropriate HTML page.
 *
 * Available pages:
 * - Home page: Index.html
 * - Programme category page: CategoryReference.html
 */
function doGet(e) {
  const requestedPage =
    e && e.parameter && e.parameter.page
      ? String(e.parameter.page).toLowerCase()
      : 'home';

  let fileName = 'Index';
  let pageTitle = 'RMC Class Schedule';

  if (requestedPage === 'categories') {
    fileName = 'CategoryReference';
    pageTitle = 'RMC Programme Category Reference';
  }

  return HtmlService
    .createTemplateFromFile(fileName)
    .evaluate()
    .setTitle(pageTitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/*===============================================================
  2. REUSABLE HTML FILES
===============================================================*/

/**
 * Includes another HTML file inside a page.
 *
 * Example:
 * <?!= include('styles'); ?>
 */
function include(fileName) {
  return HtmlService
    .createHtmlOutputFromFile(fileName)
    .getContent();
}


/**
 * Returns the current deployed web application URL.
 *
 * This URL is used for navigation between:
 * - Index.html
 * - CategoryReference.html
 *
 * @return {string} Deployed web application URL.
 */
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

/*===============================================================
  3. SCHEDULE DATA
===============================================================*/

/**
 * Retrieves schedule records according to the selected category.
 *
 * @param {string} groupName Selected programme category.
 * @return {Object[]} Matching schedule records.
 */
function getScheduleByGroup(groupName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Schedule');

  if (!sheet) {
    throw new Error(
      'The sheet named "Schedule" was not found. ' +
      'Please check the Google Sheet tab name.'
    );
  }

  const data = sheet.getDataRange().getDisplayValues();

  if (data.length < 2) {
    return [];
  }

  const headers = data[0].map(function(header) {
    return String(header).trim();
  });

  const columnMap = {
    group: headers.indexOf('Group'),
    date: headers.indexOf('Date'),
    startTime: headers.indexOf('Start Time'),
    endTime: headers.indexOf('End Time'),
    topic: headers.indexOf('Topic'),
    lecturer: headers.indexOf('Lecturer'),
    mode: headers.indexOf('Mode'),
    meetingLink: headers.indexOf('Meeting Link'),
    notes: headers.indexOf('Notes'),
    status: headers.indexOf('Status')
  };

  validateScheduleColumns(columnMap);

  return data
    .slice(1)
    .filter(function(row) {
      return String(row[columnMap.group]).trim() ===
        String(groupName).trim();
    })
    .map(function(row) {
      return {
        group: row[columnMap.group],
        date: row[columnMap.date],
        startTime: row[columnMap.startTime],
        endTime: row[columnMap.endTime],
        topic: row[columnMap.topic],
        lecturer: row[columnMap.lecturer],
        mode: row[columnMap.mode],
        meetingLink: normalizeMeetingLink(row[columnMap.meetingLink]),
        notes: row[columnMap.notes],
        status: row[columnMap.status]
      };
    });
}


/**
 * Returns a complete HTTPS Google Meet URL.
 *
 * Spreadsheet cells may display links without a protocol, which browsers
 * otherwise interpret as paths relative to the Apps Script web app.
 *
 * @param {*} meetingLink Meeting link stored in the schedule sheet.
 * @return {string} Normalized Google Meet URL, or an empty string if invalid.
 */
function normalizeMeetingLink(meetingLink) {
  const cleanLink = String(meetingLink || '').trim();

  if (!cleanLink) {
    return '';
  }

  const linkWithoutProtocol = cleanLink.replace(
    /^[a-z][a-z0-9+.-]*:\/\//i,
    ''
  );

  if (!/^meet\.google\.com\/[a-z0-9][a-z0-9/?#=&._-]*$/i.test(
    linkWithoutProtocol
  )) {
    return '';
  }

  return 'https://' + linkWithoutProtocol;
}


/*===============================================================
  4. DATA VALIDATION
===============================================================*/

/**
 * Checks that all required schedule columns exist.
 *
 * @param {Object} columnMap Schedule column locations.
 */
function validateScheduleColumns(columnMap) {
  const missingColumns = [];

  if (columnMap.group === -1) {
    missingColumns.push('Group');
  }

  if (columnMap.date === -1) {
    missingColumns.push('Date');
  }

  if (columnMap.startTime === -1) {
    missingColumns.push('Start Time');
  }

  if (columnMap.endTime === -1) {
    missingColumns.push('End Time');
  }

  if (columnMap.topic === -1) {
    missingColumns.push('Topic');
  }

  if (columnMap.lecturer === -1) {
    missingColumns.push('Lecturer');
  }

  if (columnMap.mode === -1) {
    missingColumns.push('Mode');
  }

  if (columnMap.meetingLink === -1) {
    missingColumns.push('Meeting Link');
  }

  if (columnMap.notes === -1) {
    missingColumns.push('Notes');
  }

  if (columnMap.status === -1) {
    missingColumns.push('Status');
  }

  if (missingColumns.length > 0) {
    throw new Error(
      'Missing Schedule column(s): ' +
      missingColumns.join(', ')
    );
  }
}


/*===============================================================
  5. DOWNLOAD FUNCTIONS
  Functions for downloading the schedule will be added later.
===============================================================*/


/*===============================================================
  6. GOOGLE CALENDAR FUNCTIONS
  Functions for adding sessions to Google Calendar will be
  added later.
===============================================================*/
