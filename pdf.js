/*****************************************************************
 * PROJECT:
 * Research Methodology Course
 * Programme Category & Class Schedule
 *
 * FILE:
 * pdf.gs
 *
 * PURPOSE:
 * Generates a selectable and clickable PDF schedule using a
 * temporary Google Docs document.
 *****************************************************************/


/*===============================================================
  1. PDF CONFIGURATION
===============================================================*/

const PDF_CONFIG = {
  university: 'Example University',
  organisation: 'Example Graduate School',
  courseTitle: 'Research Methodology Course',
  phase: 'Phase 2',
  semester: 'Semester 2',
  session: '2025/2026'
};


/*===============================================================
  2. MAIN PDF GENERATION FUNCTION
===============================================================*/

/**
 * Generates a PDF schedule for the selected programme category.
 *
 * Workflow:
 * 1. Retrieve schedule from Google Sheet.
 * 2. Create a temporary Google Docs document.
 * 3. Add schedule content and clickable meeting links.
 * 4. Convert the document to PDF.
 * 5. Return the PDF as Base64.
 * 6. Move the temporary Google Doc to Trash.
 *
 * @param {string} groupName Selected programme category.
 *
 * @return {Object} PDF file information.
 */
function generateSchedulePdf(groupName) {
  const schedule =
    getScheduleByGroup(groupName);

  if (!Array.isArray(schedule) || schedule.length === 0) {
    throw new Error(
      'No schedule is available for the selected category.'
    );
  }

  const displayCategory =
    getPdfCategoryDisplayName(groupName);

  const fileName =
    createPdfFileName(groupName);

  let temporaryDocumentId = '';

  try {
    const document =
      DocumentApp.create(
        'TEMP_' + fileName.replace('.pdf', '')
      );

    temporaryDocumentId =
      document.getId();

    const body =
      document.getBody();

    configurePdfDocumentBody(body);

    addPdfHeader(
    body,
    displayCategory,
    schedule
);

    addPdfScheduleTable(
      body,
      schedule
    );

    addPdfFooter(body);

    document.saveAndClose();

    /*
     * Allows Google Docs a short period to save all formatting
     * before conversion.
     */
    Utilities.sleep(700);

    const temporaryFile =
      DriveApp.getFileById(
        temporaryDocumentId
      );

    const pdfBlob =
      temporaryFile
        .getAs(MimeType.PDF)
        .setName(fileName);

    return {
      success: true,
      fileName: fileName,
      mimeType: 'application/pdf',
      base64:
        Utilities.base64Encode(
          pdfBlob.getBytes()
        )
    };

  } catch (error) {
    console.error(
      'PDF generation error:',
      error
    );

    throw new Error(
      'Unable to generate the PDF schedule: ' +
      error.message
    );

  } finally {
    /*
     * Removes the temporary Google Docs document.
     */
    if (temporaryDocumentId) {
      try {
        DriveApp
          .getFileById(temporaryDocumentId)
          .setTrashed(true);

      } catch (trashError) {
        console.error(
          'Unable to trash temporary document:',
          trashError
        );
      }
    }
  }
}


/*===============================================================
  3. DOCUMENT PAGE SETTINGS
===============================================================*/

/**
 * Sets the document margins and default page appearance.
 *
 * @param {Body} body Google Docs body.
 */
function configurePdfDocumentBody(body) {
  body
    .setMarginTop(36)
    .setMarginBottom(36)
    .setMarginLeft(38)
    .setMarginRight(38);
}


/*===============================================================
  4. PDF HEADER
===============================================================*/

/**
 * Adds the institutional and RMC headings.
 *
 * @param {Body} body Google Docs body.
 * @param {string} displayCategory Programme category display name.
 */
function addPdfHeader(
    body,
    displayCategory,
    schedule
) {
  const institution =
  body.appendParagraph(
    PDF_CONFIG.organisation
  );

  institution
  .setAlignment(
    DocumentApp.HorizontalAlignment.CENTER
  )
  .setSpacingAfter(4);

institution
  .editAsText()
  .setBold(true)
  .setFontSize(10)
  .setForegroundColor('#7A8798');


  const title =
  body.appendParagraph(
    PDF_CONFIG.courseTitle.toUpperCase()
  );

  title
  .setAlignment(
    DocumentApp.HorizontalAlignment.CENTER
  )
  .setSpacingAfter(3);

title
  .editAsText()
  .setBold(true)
  .setFontSize(18)
  .setForegroundColor('#123F70');


  const subtitle =
    body.appendParagraph(
      'PROGRAMME CATEGORY & CLASS SCHEDULE'
    );

  subtitle
    .setAlignment(
      DocumentApp.HorizontalAlignment.CENTER
    )
    .setSpacingAfter(4);

  subtitle
    .editAsText()
    .setBold(true)
    .setFontSize(12)
    .setForegroundColor('#27364A');


  const semester =
  body.appendParagraph(
    PDF_CONFIG.phase +
    ' • ' +
    PDF_CONFIG.semester +
    ' • Session ' +
    PDF_CONFIG.session
  );

  semester
    .setAlignment(
      DocumentApp.HorizontalAlignment.CENTER
    )
    .setSpacingAfter(10);

  semester
    .editAsText()
    .setFontSize(9)
    .setForegroundColor('#667085');


  body.appendHorizontalRule();


/*-------------------------------------------------------------
  PROGRAMME CATEGORY
-------------------------------------------------------------*/

const category =
  body.appendParagraph(
    displayCategory.toUpperCase()
  );

category
  .setAlignment(
    DocumentApp.HorizontalAlignment.CENTER
  )
  .setSpacingBefore(12)
  .setSpacingAfter(2);

category
  .editAsText()
  .setBold(true)
  .setFontSize(15)
  .setForegroundColor(
    getPdfCategoryColour(displayCategory)
  );


  body.appendParagraph('')
    .setSpacingAfter(2);
}


/**
 * Styles the programme-category information table.
 *
 * @param {Table} table Information table.
 * @param {string} displayCategory Category display name.
 */
function stylePdfInformationTable(
  table,
  displayCategory
) {
  const categoryColour =
    getPdfCategoryColour(
      displayCategory
    );
    /*
 * Set column widths for the information table.
 * Left column is narrower than the value column.
 */
table.setColumnWidth(0, 150);
table.setColumnWidth(1, 360);

  for (
    let rowIndex = 0;
    rowIndex < table.getNumRows();
    rowIndex++
  ) {
    const row =
      table.getRow(rowIndex);

    const labelCell =
      row.getCell(0);

    const valueCell =
      row.getCell(1);

    labelCell
      .setBackgroundColor('#F3F5F8');

    labelCell
      .editAsText()
      .setBold(true)
      .setFontSize(8)
      .setForegroundColor('#667085');

    valueCell
      .editAsText()
      .setFontSize(9)
      .setForegroundColor('#172033');
  }

  table
    .getCell(0, 1)
    .editAsText()
    .setBold(true)
    .setFontSize(11)
    .setForegroundColor(categoryColour);
}
/*===============================================================
  5. PDF SCHEDULE TABLE
===============================================================*/

/**
 * Adds the complete schedule table to the temporary Google Doc.
 *
 * @param {Body} body Google Docs document body.
 * @param {Object[]} schedule Schedule records.
 */
function addPdfScheduleTable(
  body,
  schedule
) {
  const table =
    body.appendTable();

  table
    .setBorderColor('#D7DDE6')
    .setBorderWidth(1);

  /*
   * Create the header first so that the table has two columns.
   */
  addPdfScheduleHeaderRow(table);

  /*
   * Set the column widths only after the columns exist.
   * Topic column is narrower than Class Information.
   */
  table.setColumnWidth(0, 155);
  table.setColumnWidth(1, 375);

  schedule.forEach(function(
    session,
    index
  ) {
    addPdfScheduleDataRow(
      table,
      session,
      index
    );
  });
}
/*===============================================================
  5A. PDF SCHEDULE HEADER ROW
===============================================================*/

/**
 * Adds the header row for the schedule table.
 *
 * @param {Table} table Schedule table.
 */
function addPdfScheduleHeaderRow(table) {
  const headerRow =
    table.appendTableRow();

  const topicHeader =
    headerRow.appendTableCell(
      'TOPIC'
    );

  const detailsHeader =
    headerRow.appendTableCell(
      'CLASS INFORMATION'
    );

  [
    topicHeader,
    detailsHeader
  ].forEach(function(cell) {
    cell.setBackgroundColor('#123F70');

    cell
      .editAsText()
      .setBold(true)
      .setItalic(false)
      .setUnderline(false)
      .setFontSize(9)
      .setForegroundColor('#FFFFFF');
  });
}
/*===============================================================
  6. PDF SCHEDULE DATA ROW
===============================================================*/

/**
 * Adds one class session to the PDF schedule.
 *
 * The topic is displayed in the left column, while the session
 * details are displayed in the right column.
 *
 * @param {Table} table Schedule table.
 * @param {Object} session One schedule record.
 * @param {number} index Session position.
 */
function addPdfScheduleDataRow(
  table,
  session,
  index
) {
  const row =
    table.appendTableRow();

  const rowBackground =
    index % 2 === 0
      ? '#F8FAFC'
      : '#FFFFFF';


  /*-------------------------------------------------------------
    LEFT COLUMN: TOPIC
  -------------------------------------------------------------*/

  const topicCell =
    row.appendTableCell(
      String(session.topic || '-')
    );

  topicCell
    .setBackgroundColor(rowBackground)
    .setVerticalAlignment(
      DocumentApp.VerticalAlignment.CENTER
    );

  topicCell
    .editAsText()
    .setBold(true)
    .setItalic(false)
    .setUnderline(false)
    .setFontSize(10)
    .setForegroundColor('#123F70');


  /*-------------------------------------------------------------
    RIGHT COLUMN: CLASS INFORMATION
  -------------------------------------------------------------*/

  const detailsCell =
    row.appendTableCell();

  detailsCell
    .setBackgroundColor(rowBackground)
    .setVerticalAlignment(
      DocumentApp.VerticalAlignment.CENTER
    );

  addSessionDetailParagraph(
    detailsCell,
    'Date',
    session.date || '-'
  );

  addSessionDetailParagraph(
    detailsCell,
    'Time',
    buildPdfTimeDisplay(
      session.startTime,
      session.endTime
    )
  );

  addSessionDetailParagraph(
    detailsCell,
    'Lecturer',
    session.lecturer || '-'
  );

  addSessionDetailParagraph(
    detailsCell,
    'Mode',
    session.mode || '-'
  );

  if (session.notes) {
    addSessionDetailParagraph(
      detailsCell,
      'Notes',
      session.notes
    );
  }

  addPdfMeetingLink(
    detailsCell,
    session.meetingLink
  );
}
/*===============================================================
  6A. SESSION DETAIL PARAGRAPH
===============================================================*/

/**
 * Adds one labelled class-detail paragraph.
 *
 * @param {TableCell} cell Destination table cell.
 * @param {string} label Detail label.
 * @param {*} value Detail value.
 */
function addSessionDetailParagraph(
  cell,
  label,
  value
) {
  const paragraph =
    cell.appendParagraph(
      label + ': ' + String(value || '-')
    );

  paragraph
    .setSpacingAfter(2);

  const text =
    paragraph.editAsText();

  /*
   * Reset inherited formatting from any previous hyperlink.
   */
  text
    .setFontSize(8.5)
    .setBold(false)
    .setItalic(false)
    .setUnderline(false)
    .setForegroundColor('#27364A');

  /*
   * Make only the label bold.
   * The end offset is inclusive.
   */
  text.setBold(
    0,
    label.length,
    true
  );
}

/*===============================================================
  7. CLICKABLE MEETING LINK
===============================================================*/

/**
 * Adds a clickable and selectable meeting link.
 *
 * @param {TableCell} cell Destination table cell.
 * @param {*} meetingLink Meeting URL.
 */
function addPdfMeetingLink(
  cell,
  meetingLink
) {
  const cleanLink =
    String(meetingLink || '').trim();


  /*-------------------------------------------------------------
    MEETING LINK LABEL
  -------------------------------------------------------------*/

  const labelParagraph =
    cell.appendParagraph(
      'Meeting Link'
    );

  labelParagraph
    .setSpacingBefore(3)
    .setSpacingAfter(1);

  labelParagraph
    .editAsText()
    .setBold(true)
    .setItalic(false)
    .setUnderline(false)
    .setFontSize(8.5)
    .setForegroundColor('#27364A');


  /*-------------------------------------------------------------
    MEETING LINK NOT AVAILABLE
  -------------------------------------------------------------*/

  if (!cleanLink) {
    const pendingParagraph =
      cell.appendParagraph(
        'To be announced'
      );

    pendingParagraph
      .setSpacingAfter(1);

    pendingParagraph
      .editAsText()
      .setBold(false)
      .setItalic(true)
      .setUnderline(false)
      .setFontSize(8.5)
      .setForegroundColor('#B26A00');

    return;
  }


  /*-------------------------------------------------------------
    CLICKABLE MEETING URL
  -------------------------------------------------------------*/

  const linkParagraph =
    cell.appendParagraph(
      cleanLink
    );

  linkParagraph
    .setSpacingAfter(1);

  const linkText =
    linkParagraph.editAsText();

  linkText
    .setBold(false)
    .setItalic(false)
    .setUnderline(true)
    .setFontSize(8.5)
    .setForegroundColor('#1269A8')
    .setLinkUrl(cleanLink);
}
/*===============================================================
  8. PDF FOOTER
===============================================================*/

/**
 * Adds the footer section.
 *
 * @param {Body} body Google Docs document body.
 */
function addPdfFooter(body) {

  body.appendHorizontalRule();

  const title =
    body.appendParagraph(
      'IMPORTANT NOTICE'
    );

  title
    .setAlignment(
      DocumentApp.HorizontalAlignment.CENTER
    );

  title
    .editAsText()
    .setBold(true)
    .setFontSize(10)
    .setForegroundColor('#C79A2D');


  const notice =
    body.appendParagraph(
      'This schedule is subject to change.\n' +
      'Please refer to the Research Methodology Course webpage\n' +
      'for the latest class schedule and updated meeting links.'
    );

  notice
    .setAlignment(
      DocumentApp.HorizontalAlignment.CENTER
    );

  notice
    .editAsText()
    .setFontSize(9)
    .setForegroundColor('#555555');


  body.appendParagraph('');

  const school =
    body.appendParagraph(
      'Example Graduate School\n' +
      'Example University'
    );

  school
    .setAlignment(
      DocumentApp.HorizontalAlignment.CENTER
    );

  school
    .editAsText()
    .setBold(true)
    .setFontSize(9)
    .setForegroundColor('#123F70');
}

/*===============================================================
  9. PDF HELPER FUNCTIONS
===============================================================*/

/**
 * Returns a suitable PDF file name.
 *
 * @param {string} groupName Programme category.
 * @return {string} PDF filename.
 */
function createPdfFileName(groupName) {
  const safeCategory =
    String(groupName || 'Schedule')
      .replace(/&/g, 'and')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '');

  return [
    'RMC',
    'Phase2',
    safeCategory,
    'Semester2',
    '2025-2026'
  ].join('_') + '.pdf';
}


/**
 * Returns the category display name.
 *
 * @param {string} groupName Stored category name.
 * @return {string} Display category name.
 */
function getPdfCategoryDisplayName(
  groupName
) {
  if (groupName === 'Social Science') {
    return 'Social Sciences';
  }

  return groupName;
}


/**
 * Returns the colour for a programme category.
 *
 * @param {string} category Category name.
 * @return {string} Hexadecimal colour.
 */
function getPdfCategoryColour(category) {
  const colourMap = {
    'Science': '#237A43',
    'Science & Technology': '#1269A8',
    'Social Science': '#DF681E',
    'Social Sciences': '#DF681E'
  };

  return colourMap[category] || '#123F70';
}


/**
 * Creates a readable time range.
 *
 * @param {*} startTime Start time.
 * @param {*} endTime End time.
 * @return {string} Time range.
 */
function buildPdfTimeDisplay(
  startTime,
  endTime
) {
  const start =
    String(startTime || '').trim();

  const end =
    String(endTime || '').trim();

  if (start && end) {
    return start + ' – ' + end;
  }

  return start || end || '-';
}


/**
 * Returns the PDF generation date in Malaysia time.
 *
 * @return {string} Formatted date and time.
 */
function formatPdfGeneratedDate() {
  return Utilities.formatDate(
    new Date(),
    'Asia/Kuala_Lumpur',
    'dd MMMM yyyy, hh:mm a'
  );
}
/*===============================================================
  10. TEMPORARY PDF TEST
  Delete after successful authorisation.
===============================================================*/

function testGenerateSciencePdf() {
  const result =
    generateSchedulePdf('Science');

  console.log(
    result.fileName
  );
}
