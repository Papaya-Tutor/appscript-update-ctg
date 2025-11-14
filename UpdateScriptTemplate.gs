/**
 * Update script for Closing The Gap Spreadsheet
 * 
 * INSTRUCTIONS:
 * 1. Copy this complete code into the Apps Script editor of the generated spreadsheet
 * 2. Save the project
 * 3. Run onOpen() once to create the menu
 * 4. Use the menu "🔄 Update Closing The Gap" > "Update" to update the data
 */

// Function that runs when the spreadsheet is opened to create the menu
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🔄 Update Closing The Gap')
    .addItem('Start Update!', 'updateClosingTheGap')
    .addToUi();
}

// Main function to update the spreadsheet
function updateClosingTheGap() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const currentSS = SpreadsheetApp.getActiveSpreadsheet();
    
    // Read configuration from _configuration sheet
    const config = readConfiguration(currentSS);
    if (!config) {
      ui.alert('Error: Could not read configuration. Make sure the _configuration sheet exists.');
      return;
    }
    
    // Show informational message before starting
    const response = ui.alert(
      'Update Closing The Gap',
      'The spreadsheet update will begin. This may take several minutes.\n\nPlease do not close this window or the spreadsheet until the process is complete.\n\nDo you want to continue?',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (response !== ui.Button.OK) {
      return; // User cancelled
    }
    
    // Execute update directly (everything on server, no authorization issues)
    try {
      updateSpreadsheet(
        currentSS,
        config.SPREADSHEET_OPERATIONS_ID,
        config.accountId,
        JSON.parse(config.subjectIds),
        config.gradeId,
        config.SPREADSHEET_RUBRICS_ID,
        config.SPREADSHEET_ATTENDANCE_ID,
        config.ACCOUNTABILITY_INFORMATION_API,
        config.ACCOUNTABILITY_INFORMATION_API_TOKEN
      );
      
      // Show success message
      ui.alert('Update Completed', 'The spreadsheet has been updated successfully!', ui.ButtonSet.OK);
      
    } catch (error) {
      Logger.log('Error in updateClosingTheGap during update: ' + error);
      
      // Show error message
      ui.alert('Update Error', 'An error occurred while updating the spreadsheet:\n\n' + error.toString(), ui.ButtonSet.OK);
    }
    
  } catch (error) {
    Logger.log('Error in updateClosingTheGap: ' + error);
    ui.alert('Error updating: ' + error.toString());
  }
}



// Function to read existing notes before clearing the sheet
function readExistingNotes(sheet, programsWithStudentsAndLessons) {
  try {
    const notesMap = {};
    
    // If sheet is empty or has no data, return empty map
    if (sheet.getLastRow() <= 1) {
      Logger.log('Empty sheet, no notes to preserve');
      return notesMap;
    }
    
    Logger.log('Reading existing notes before clearing...');
    
    // Read entire sheet
    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), 5); // Ensure we read at least to column E
    if (lastRow <= 1) {
      return notesMap;
    }
    
    const allData = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    
    // Create a map of program titles to program_ids
    const titleToProgramMap = {};
    programsWithStudentsAndLessons.forEach(program => {
      titleToProgramMap[program.title] = program.program_id;
    });
    
    // Iterate through rows to find programs and their students
    let currentProgramId = null;
    let headerRowFound = false;
    
    for (let rowIdx = 0; rowIdx < allData.length; rowIdx++) {
      const rowData = allData[rowIdx];
      const rowNumber = rowIdx + 1; // Rows start at 1
      
      // Look for program titles (in column B, in merged ranges B2:E7)
      // Titles are in rows where B has a value and contains "Grade -"
      const cellB = rowData[1]; // Column B (index 1)
      
      // If we find a program title
      if (cellB && typeof cellB === 'string' && cellB.includes('Grade -')) {
        // Check if this title matches any of our programs
        const matchingProgram = programsWithStudentsAndLessons.find(p => p.title === cellB);
        if (matchingProgram) {
          currentProgramId = matchingProgram.program_id;
          headerRowFound = false; // Reset header flag
          Logger.log('Found program: ' + cellB + ' (ID: ' + currentProgramId + ') at row ' + rowNumber);
          // Skip the following rows that are part of title and summary (approximately 9 rows until headers)
          continue;
        }
      }
      
      // Look for header row (contains "Tutor Scheduled" in column B)
      if (currentProgramId && !headerRowFound) {
        const headerCellB = rowData[1]; // Column B
        if (headerCellB && typeof headerCellB === 'string' && headerCellB.includes('Tutor Scheduled')) {
          headerRowFound = true;
          Logger.log('Found header row at row ' + rowNumber);
          continue; // Skip header row
        }
      }
      
      // If we already found the header and we're in a student data row
      if (currentProgramId && headerRowFound && rowData[4]) { // Column E has student name
        const studentName = rowData[4] ? rowData[4].toString().trim() : '';
        const note = rowData[2] ? rowData[2].toString().trim() : ''; // Column C (Notes)
        
        // Only save if there's a student name (even if note is empty, to preserve the field)
        if (studentName) {
          const noteKey = currentProgramId + '|' + studentName;
          // Save note even if empty (to maintain the field)
          notesMap[noteKey] = note || '';
          if (note) {
            Logger.log('Note saved for: ' + noteKey + ' = ' + note);
          }
        }
      }
      
      // If we find an empty row after data, it might be the start of a new program
      // Check if the next row has a program title
      if (rowIdx < allData.length - 1) {
        const nextRowData = allData[rowIdx + 1];
        const nextCellB = nextRowData[1];
        if (nextCellB && typeof nextCellB === 'string' && nextCellB.includes('Grade -')) {
          // Next row is a new program, reset
          currentProgramId = null;
          headerRowFound = false;
        }
      }
    }
    
    Logger.log('Total notes read: ' + Object.keys(notesMap).length);
    return notesMap;
    
  } catch (error) {
    Logger.log('Error reading existing notes: ' + error);
    return {}; // Return empty map on error
  }
}

// Function to read configuration from _configuration sheet
function readConfiguration(ss) {
  try {
    let configSheet = ss.getSheetByName('_configuration');
    if (!configSheet) {
      Logger.log('_configuration sheet not found');
      return null;
    }
    
    const data = configSheet.getRange(2, 1, configSheet.getLastRow() - 1, 2).getValues();
    const config = {};
    
    data.forEach(row => {
      if (row[0] && row[1]) {
        config[row[0]] = row[1];
      }
    });
    
    // Validate that we have all required data
    const requiredKeys = [
      'SPREADSHEET_OPERATIONS_ID',
      'SPREADSHEET_RUBRICS_ID',
      'SPREADSHEET_ATTENDANCE_ID',
      'ACCOUNTABILITY_INFORMATION_API',
      'ACCOUNTABILITY_INFORMATION_API_TOKEN',
      'accountId',
      'subjectIds',
      'gradeId'
    ];
    
    for (let key of requiredKeys) {
      if (!config[key]) {
        Logger.log('Missing configuration key: ' + key);
        return null;
      }
    }
    
    return config;
  } catch (error) {
    Logger.log('Error reading configuration: ' + error);
    return null;
  }
}

// Main function to update the spreadsheet (adapted from createSpreadsheet)
function updateSpreadsheet(
  currentSS,
  operationsId,
  accountId,
  subjectIds,
  gradeId,
  rubricsId,
  attendanceId,
  accountabilityApi,
  accountabilityToken
) {
  try {
    const ss = SpreadsheetApp.openById(operationsId);
    
    // Get names for information
    const accountSheet = ss.getSheetByName('account');
    const accountData = accountSheet.getRange(2, 1, accountSheet.getLastRow() - 1, 6).getValues();
    const accountName = accountData.find(row => row[0] == accountId)?.[5] || accountId;
    
    const subjectSheet = ss.getSheetByName('subject');
    const subjectData = subjectSheet.getRange(2, 1, subjectSheet.getLastRow() - 1, 2).getValues();
    const subjectNames = subjectIds.map(id => 
      subjectData.find(row => row[0] == id)?.[1] || id
    );
    
    const gradeSheet = ss.getSheetByName('grade');
    const gradeData = gradeSheet.getRange(2, 1, gradeSheet.getLastRow() - 1, 3).getValues();
    const gradeName = gradeData.find(row => row[0] == gradeId)?.[0] || gradeId;
    
    // STEP 1: Get curriculum_subject_ids from selected subjects
    const curriculumSubjectSheet = ss.getSheetByName('curriculum_subject');
    const curriculumSubjectData = curriculumSubjectSheet.getRange(2, 1, curriculumSubjectSheet.getLastRow() - 1, 3).getValues();
    
    const curriculumSubjectIds = curriculumSubjectData
      .filter(row => subjectIds.includes(row[2]))
      .map(row => row[0])
      .filter(id => id);
    
    Logger.log('Curriculum Subject IDs found: ' + curriculumSubjectIds.length);
    
    // STEP 2: Get programs that match account_id and curriculum_subject_id
    const programSheet = ss.getSheetByName('program');
    const programData = programSheet.getRange(2, 1, programSheet.getLastRow() - 1, 3).getValues();
    
    const programsFiltered = programData
      .filter(row => 
        row[0] && 
        row[1] == accountId && 
        curriculumSubjectIds.includes(row[2])
      )
      .map(row => ({
        program_id: row[0],
        account_id: row[1],
        curriculum_subject_id: row[2]
      }));
    
    Logger.log('Programs filtered by account and subjects: ' + programsFiltered.length);
    
    // STEP 3: Filter programs that have groups with the grade_id
    const groupSheet = ss.getSheetByName('group');
    const groupData = groupSheet.getRange(2, 1, groupSheet.getLastRow() - 1, 3).getValues();
    
    const programIdsWithGrade = groupData
      .filter(row => row[1] && row[2] == gradeId)
      .map(row => row[1])
      .filter(id => id);
    
    Logger.log('Program IDs with selected grade: ' + programIdsWithGrade.length);
    
    // STEP 4: Filter final programs
    const finalPrograms = programsFiltered
      .filter(program => programIdsWithGrade.includes(program.program_id));
    
    Logger.log('Final programs: ' + finalPrograms.length);
    
    // STEP 5: Pre-load student_ids
    Logger.log('=== Pre-loading student_ids ===');
    const scheduleSheet = ss.getSheetByName('schedule');
    const assignmentSheet = ss.getSheetByName('assignment');
    const allStudentIds = new Set();
    const programIds = finalPrograms.map(p => p.program_id);
    
    finalPrograms.forEach(program => {
      const groupIds = groupData
        .filter(row => row[1] == program.program_id && row[2] == gradeId)
        .map(row => row[0])
        .filter(id => id);
      
      if (groupIds.length > 0) {
        const scheduleData = scheduleSheet.getRange(2, 1, scheduleSheet.getLastRow() - 1, 2).getValues();
        const scheduleIds = scheduleData
          .filter(row => groupIds.includes(row[1]))
          .map(row => row[0])
          .filter(id => id);
        
        if (scheduleIds.length > 0) {
          const assignmentData = assignmentSheet.getRange(2, 1, assignmentSheet.getLastRow() - 1, 3).getValues();
          assignmentData
            .filter(row => scheduleIds.includes(row[1]))
            .forEach(row => {
              if (row[2]) allStudentIds.add(row[2]);
            });
        }
      }
    });
    
    const studentIdsArray = Array.from(allStudentIds);
    Logger.log('Total unique student IDs: ' + studentIdsArray.length);
    
    // Get student_names
    const studentSheet = ss.getSheetByName('student');
    const studentData = studentSheet.getRange(2, 1, studentSheet.getLastRow() - 1, 10).getValues();
    const studentNames = studentData
      .filter(row => studentIdsArray.includes(row[0]))
      .map(row => row[9])
      .filter(name => name);
    
    Logger.log('Total unique student names: ' + studentNames.length);
    
    // STEP 6: Load indices ONCE
    const evaluationsAndTutorsIndex = loadEvaluationsIndexUpdate(rubricsId, programIds, studentIdsArray);
    const attendanceIndex = loadAttendanceIndexUpdate(attendanceId, programIds, studentNames);
    const prerequisitesIndex = loadPrerequisitesIndexUpdate(ss);
    
    // STEP 7: Get school_id from account
    const schoolId = accountData.find(row => row[0] == accountId)?.[3];
    let schoolName = '';
    if (schoolId) {
      const schoolSheet = ss.getSheetByName('schools');
      const schoolData = schoolSheet.getRange(2, 1, schoolSheet.getLastRow() - 1, 3).getValues();
      schoolName = schoolData.find(row => row[0] == schoolId)?.[2] || '';
    }
    
    Logger.log('School Name: ' + schoolName);
    
    // STEP 8: Get students from each program with pre-loaded indices
    const programsWithStudentsAndLessons = finalPrograms.map(program => {
      const students = getStudentsByProgramUpdate(ss, program.program_id, gradeId, evaluationsAndTutorsIndex, attendanceIndex, prerequisitesIndex);
      
      // Get subject name from program
      const curriculumSubject = curriculumSubjectData.find(row => row[0] == program.curriculum_subject_id);
      const subjectId = curriculumSubject ? curriculumSubject[2] : null;
      const subjectName = subjectId ? (subjectData.find(row => row[0] == subjectId)?.[1] || '') : '';
      
      // Get accountability information for this program
      const accountabilityData = getAccountabilityInformationUpdate(students, subjectName, accountabilityApi, accountabilityToken);
      
      // Add accountability to each student
      const studentsWithAccountability = students.map(student => {
        const accountability = accountabilityData[student.local_id] || null;
        
        if (accountability) {
          return {
            ...student,
            accountability: accountability,
            teks_needed: accountability.teks_needed || 0,
            hours_needed: accountability.hours_needed || 0
          };
        } else {
          return {
            ...student,
            accountability: null,
            teks_needed: 0,
            hours_needed: 0
          };
        }
      });
      
      const orderedLessons = getOrderedLessonsSummaryUpdate(ss, program.program_id, studentsWithAccountability, gradeId, prerequisitesIndex);
      const programSummary = calculateProgramSummaryUpdate(studentsWithAccountability);
      
      const programTitle = `${gradeName} Grade - ${subjectName}`;
      
      Logger.log('Program ' + program.program_id + ' Summary - Standards Total: ' + programSummary.standards.total + ', Students: ' + studentsWithAccountability.length);
      Logger.log('Program Title: ' + programTitle);
      
      return {
        ...program,
        title: programTitle,
        subject_name: subjectName,
        students: studentsWithAccountability,
        lessons_summary: orderedLessons,
        summary: programSummary
      };
    });
    
    // STEP 9: Get report sheet and read existing notes before clearing
    let sheet = currentSS.getSheetByName('Closing The Gap Report');
    if (!sheet) {
      sheet = currentSS.insertSheet('Closing The Gap Report');
    }
    
    // Read existing notes before clearing
    const notesMap = readExistingNotes(sheet, programsWithStudentsAndLessons);
    
    // Clear sheet completely
    sheet.clear();
    
    // Configure spreadsheet locale to use dot as decimal separator
    try {
      currentSS.setSpreadsheetLocale('en_US');
      Logger.log('Spreadsheet locale configured to en_US (dot decimal)');
    } catch (localeError) {
      Logger.log('Error configuring locale: ' + localeError);
    }
    
    // STEP 10: Format and fill spreadsheet (copied from createSpreadsheet)
    let currentRow = 2; // Start at row 2 (row 1 empty)
    
    programsWithStudentsAndLessons.forEach((program, programIndex) => {
      Logger.log('Generating content for program: ' + program.program_id);
      
      // PROGRAM TITLE (B2:E7 merged)
      const titleRange = sheet.getRange(currentRow, 2, 6, 4);
      titleRange.merge();
      titleRange.setValue(program.title);
      titleRange.setFontFamily('Poppins');
      titleRange.setFontSize(50);
      titleRange.setFontWeight('bold');
      titleRange.setHorizontalAlignment('center');
      titleRange.setVerticalAlignment('middle');
      titleRange.setWrap(true);
      
      // SUMMARY TABLE (G2:L8)
      const summaryStartRow = currentRow;
      
      // G2: "Summary" header
      const summaryHeaderRange = sheet.getRange(summaryStartRow, 7, 1, 1);
      summaryHeaderRange.setValue('Summary');
      summaryHeaderRange.setFontFamily('Poppins');
      summaryHeaderRange.setFontSize(12);
      summaryHeaderRange.setFontWeight('bold');
      summaryHeaderRange.setBackground('#ff6d01');
      summaryHeaderRange.setHorizontalAlignment('center');
      summaryHeaderRange.setBorder(true, true, true, true, true, true);
      
      // H2:J2: "AVG", "MIN", "TOTAL"
      const summaryHeaders = [['AVG', 'MIN', 'TOTAL']];
      const summaryHeadersRange = sheet.getRange(summaryStartRow, 8, 1, 3);
      summaryHeadersRange.setValues(summaryHeaders);
      summaryHeadersRange.setFontFamily('Poppins');
      summaryHeadersRange.setFontSize(12);
      summaryHeadersRange.setFontWeight('bold');
      summaryHeadersRange.setBackground('#ff9900');
      summaryHeadersRange.setFontColor('#ffffff');
      summaryHeadersRange.setHorizontalAlignment('center');
      summaryHeadersRange.setBorder(true, true, true, true, true, true);
      
      // Filas de datos del summary (3-7)
      const summaryRows = [
        ['TTMS', parseFloat(program.summary.ttms.avg.toFixed(2)), parseFloat(program.summary.ttms.min.toFixed(2)), parseFloat(program.summary.ttms.total.toFixed(2))],
        ['Attendance', program.summary.attendance.avg, program.summary.attendance.min, program.summary.attendance.total],
        ['Standards', parseFloat(program.summary.standards.avg.toFixed(2)), parseFloat(program.summary.standards.min.toFixed(2)), parseFloat(program.summary.standards.total.toFixed(2))],
        ['Time In Session', parseFloat(program.summary.time_in_session.avg.toFixed(2)), parseFloat(program.summary.time_in_session.min.toFixed(2)), parseFloat(program.summary.time_in_session.total.toFixed(2))],
        ['Total Time', parseFloat(program.summary.total_time.avg.toFixed(2)), parseFloat(program.summary.total_time.min.toFixed(2)), parseFloat(program.summary.total_time.total.toFixed(2))]
      ];
      
      const summaryDataRange = sheet.getRange(summaryStartRow + 1, 7, 5, 4);
      summaryDataRange.setValues(summaryRows);
      summaryDataRange.setFontFamily('Poppins');
      summaryDataRange.setFontSize(12);
      summaryDataRange.setFontWeight('bold');
      summaryDataRange.setBorder(true, true, true, true, true, true);
      
      // Format numbers to 2 decimals for all summary metrics (H3:J7)
      sheet.getRange(summaryStartRow + 1, 8, 5, 3).setNumberFormat('0.00');
      
      // Format attendance as % (H4:J4)
      sheet.getRange(summaryStartRow + 2, 8, 1, 3).setNumberFormat('0.00%');
      
      // TABLE HEADERS (row 11)
      const headerRow = currentRow + 9;
      const titleRow = headerRow - 1;
      
      // Set height of title and header rows (42 pixels)
      sheet.setRowHeight(titleRow, 42);
      sheet.setRowHeight(headerRow, 42);
      
      const staticHeaders = [
        'Tutor Scheduled', 'Notes', 'Language', 'Student Name', 
        'Current Band Level', 'Target Band Level', 'TTMS (hr)',
        'Effective Time %', 'Effective Time (hrs)', 'Lost Time (hrs)', 
        'Present Time (hrs)', 'Total Time (hrs)', 'Attendance', 'Total Mastered Standards', 
        'Welcome Form', 'Strenghtsfinder Test', 
        'Previous Grades', 'Current Grade', 'Completion %', 'Progress',
        'Hours Needed', 'Hours Remaining',
        "Today's Class P1", "Today's Class P2"
      ];
      
      // Set static column widths
      const columnWidths = {
        2: 190, 3: 135, 4: 120, 5: 210, 6: 135, 7: 135, 8: 120, 9: 120, 10: 120,
        11: 120, 12: 120, 13: 120, 14: 120, 15: 120, 16: 145, 17: 145, 18: 120,
        19: 120, 20: 120, 21: 120, 22: 120, 23: 120, 24: 120, 25: 120
      };
      
      // Apply column widths
      Object.keys(columnWidths).forEach(col => {
        sheet.setColumnWidth(parseInt(col), columnWidths[col]);
      });
      
      // Columns B-Y for static headers (24 columns)
      const staticHeadersRange = sheet.getRange(headerRow, 2, 1, 24);
      staticHeadersRange.setValues([staticHeaders]);
      staticHeadersRange.setFontFamily('Poppins');
      staticHeadersRange.setFontSize(12);
      staticHeadersRange.setFontWeight('bold');
      staticHeadersRange.setBackground('#ff6d01');
      staticHeadersRange.setHorizontalAlignment('center');
      staticHeadersRange.setVerticalAlignment('middle');
      staticHeadersRange.setWrap(true);
      staticHeadersRange.setBorder(true, true, true, true, true, true);
      
      // Aplicar colores específicos a headers individuales
      sheet.getRange(headerRow, 15).setBackground('#e69138'); // Total Mastered Standards
      sheet.getRange(headerRow, 18, 1, 4).setBackground('#ff9900'); // TEKS Needed headers
      sheet.getRange(headerRow, 24).setBackground('#ff0000'); // Today's Class P1
      sheet.getRange(headerRow, 25).setBackground('#4285f4'); // Today's Class P2
      
      // Unir verticalmente las celdas de headers individuales (B-Q)
      for (let col = 2; col <= 17; col++) {
        const cellRange = sheet.getRange(titleRow, col, 2, 1);
        cellRange.merge();
        if (col === 15) {
          cellRange.setBackground('#e69138');
        } else {
          cellRange.setBackground('#ff6d01');
        }
        cellRange.setWrap(true);
        cellRange.setBorder(true, true, true, true, true, true);
      }
      
      // "TEKS Needed" title and subcolumns
      const teksNeededTitleRange = sheet.getRange(titleRow, 18, 1, 4);
      teksNeededTitleRange.merge();
      teksNeededTitleRange.setValue('TEKS Needed');
      teksNeededTitleRange.setFontFamily('Poppins');
      teksNeededTitleRange.setFontSize(12);
      teksNeededTitleRange.setFontWeight('bold');
      teksNeededTitleRange.setBackground('#ff6d01');
      teksNeededTitleRange.setHorizontalAlignment('center');
      teksNeededTitleRange.setVerticalAlignment('middle');
      teksNeededTitleRange.setWrap(true);
      teksNeededTitleRange.setBorder(true, true, true, true, true, true);
      
      // Headers individuales en headerRow
      const teksHeaders = ['Previous Grades', 'Current Grade', 'Completion %', 'Progress'];
      for (let i = 0; i < 4; i++) {
        const headerCell = sheet.getRange(headerRow, 18 + i);
        headerCell.setValue(teksHeaders[i]);
        headerCell.setFontFamily('Poppins');
        headerCell.setFontSize(12);
        headerCell.setFontWeight('bold');
        headerCell.setBackground('#ff9900');
        headerCell.setHorizontalAlignment('center');
        headerCell.setVerticalAlignment('middle');
        headerCell.setWrap(true);
        headerCell.setBorder(true, true, true, true, true, true);
      }
      
      // Vertically merge columns V-W (22-23)
      for (let col = 22; col <= 23; col++) {
        const cellRange = sheet.getRange(titleRow, col, 2, 1);
        cellRange.merge();
        cellRange.setBackground('#ff6d01');
        cellRange.setWrap(true);
        cellRange.setBorder(true, true, true, true, true, true);
      }
      
      // Vertically merge Today's Class P1 (column X, 24)
      const p1CellRange = sheet.getRange(titleRow, 24, 2, 1);
      p1CellRange.merge();
      p1CellRange.setBackground('#ff0000');
      p1CellRange.setWrap(true);
      p1CellRange.setBorder(true, true, true, true, true, true);
      
      // Vertically merge Today's Class P2 (column Y, 25)
      const p2CellRange = sheet.getRange(titleRow, 25, 2, 1);
      p2CellRange.merge();
      p2CellRange.setBackground('#4285f4');
      p2CellRange.setWrap(true);
      p2CellRange.setBorder(true, true, true, true, true, true);
      
      // Dynamic headers (lesson codes)
      const lessonsCodes = program.lessons_summary.map(lesson => {
        if (lesson.nickname && lesson.nickname.trim() !== '') {
          return lesson.nickname.trim() + ' - ' + lesson.code;
        }
        return lesson.code;
      });
      const lessonsStartCol = 26; // Column Z
      
      if (lessonsCodes.length > 0) {
        // Set width of 80 for all lesson columns
        for (let i = 0; i < lessonsCodes.length; i++) {
          try {
            sheet.setColumnWidth(lessonsStartCol + i, 80);
          } catch (e) {
            Logger.log('Error setting lesson column width ' + (lessonsStartCol + i) + ': ' + e);
          }
        }
        
        const dynamicHeadersRange = sheet.getRange(headerRow, lessonsStartCol, 1, lessonsCodes.length);
        dynamicHeadersRange.setValues([lessonsCodes]);
        dynamicHeadersRange.setFontFamily('Poppins');
        dynamicHeadersRange.setFontSize(12);
        dynamicHeadersRange.setFontWeight('bold');
        dynamicHeadersRange.setBackground('#f9cb9c');
        dynamicHeadersRange.setHorizontalAlignment('center');
        dynamicHeadersRange.setVerticalAlignment('middle');
        dynamicHeadersRange.setWrap(true);
        dynamicHeadersRange.setBorder(true, true, true, true, true, true);
        
        // Add links and notes to lesson headers
        program.lessons_summary.forEach((lesson, index) => {
          const headerCell = sheet.getRange(headerRow, lessonsStartCol + index);
          
          if (lesson.material_link && lesson.material_link.trim() !== '') {
            try {
              const displayText = lesson.nickname && lesson.nickname.trim() !== '' 
                ? lesson.nickname.trim() + ' - ' + lesson.code 
                : lesson.code;
              headerCell.setFormula('=HYPERLINK("' + lesson.material_link.trim() + '","' + displayText + '")');
            } catch (e) {
              Logger.log('Error setting link in header for lesson ' + lesson.code + ': ' + e);
            }
          }
          
          if (lesson.description && lesson.description.trim() !== '') {
            try {
              headerCell.setNote(lesson.description.trim());
            } catch (e) {
              Logger.log('Error setting note in header for lesson ' + lesson.code + ': ' + e);
            }
          }
        });
        
        // "STUDENT'S INDIVIDUAL LEARNING PATH" title
        const learningPathTitleRange = sheet.getRange(titleRow, lessonsStartCol, 1, lessonsCodes.length);
        learningPathTitleRange.merge();
        learningPathTitleRange.setValue("STUDENT'S INDIVIDUAL LEARNING PATH");
        learningPathTitleRange.setFontFamily('Poppins');
        learningPathTitleRange.setFontSize(12);
        learningPathTitleRange.setFontWeight('bold');
        learningPathTitleRange.setBackground('#ff6d01');
        learningPathTitleRange.setHorizontalAlignment('center');
        learningPathTitleRange.setVerticalAlignment('middle');
        learningPathTitleRange.setWrap(true);
        learningPathTitleRange.setBorder(true, true, true, true, true, true);
      }
      
      // Headers after lessons
      const postLessonsHeaders = [
        'Current Grade Codes +2', 'Total # of Codes Needed', 'Blocked Codes', 'MASTERED Code', 'Completion %'
      ];
      const postLessonsStartCol = lessonsStartCol + lessonsCodes.length;
      
      if (postLessonsHeaders.length > 0) {
        // Set width of 135 for all columns after lessons
        for (let i = 0; i < postLessonsHeaders.length; i++) {
          try {
            sheet.setColumnWidth(postLessonsStartCol + i, 135);
          } catch (e) {
            Logger.log('Error setting post-lessons column width ' + (postLessonsStartCol + i) + ': ' + e);
          }
        }
        
        const postLessonsHeadersRange = sheet.getRange(headerRow, postLessonsStartCol, 1, postLessonsHeaders.length);
        postLessonsHeadersRange.setValues([postLessonsHeaders]);
        postLessonsHeadersRange.setFontFamily('Poppins');
        postLessonsHeadersRange.setFontSize(12);
        postLessonsHeadersRange.setFontWeight('bold');
        postLessonsHeadersRange.setBackground(null);
        postLessonsHeadersRange.setHorizontalAlignment('center');
        postLessonsHeadersRange.setVerticalAlignment('middle');
        postLessonsHeadersRange.setWrap(true);
        postLessonsHeadersRange.setBorder(true, true, true, true, true, true);
        
        // Vertically merge columns after lessons
        for (let i = 0; i < postLessonsHeaders.length; i++) {
          const col = postLessonsStartCol + i;
          const cellRange = sheet.getRange(titleRow, col, 2, 1);
          cellRange.merge();
          cellRange.setBackground(null);
          cellRange.setWrap(true);
          cellRange.setBorder(true, true, true, true, true, true);
        }
      }
      
      // TABLE CONTENT (student data)
      let dataRow = headerRow + 1;
      
      program.students.forEach(student => {
        // Calculate additional metrics
        const currentGrade = student.accountability && student.accountability.current_grade ? parseInt(student.accountability.current_grade) : 0;
        const currentPl = student.accountability && student.accountability.current_pl ? student.accountability.current_pl : '';
        const targetPl = student.accountability && student.accountability.target_pl ? student.accountability.target_pl : '';
        const teksNeeded = student.teks_needed || 0;
        const hoursNeeded = parseFloat(student.hours_needed || 0);
        
        // Crear mapa de lessons del student
        const studentLessonsMap = {};
        student.lessons.forEach(lesson => {
          studentLessonsMap[lesson.code] = lesson;
        });
        
        // Calculate blocked_codes and mastered_code
        let blockedCodes = 0;
        let masteredCode = student.total_mastered || 0;
        
        if (program.lessons_summary.length > 0) {
          program.lessons_summary.forEach(lessonSummary => {
            if (!studentLessonsMap[lessonSummary.code]) {
              blockedCodes++;
            }
          });
        }
        
        // Calculate completion_percent
        const totalCodes = blockedCodes + masteredCode;
        const completionPercent = totalCodes > 0 ? teksNeeded / totalCodes : 0;
        
        // Calculate previous_grades
        const previousGrades = teksNeeded - currentGrade;
        
        // Calculate current_grade_codes_plus2
        const currentGradeCodesPlus2 = currentGrade + 2;
        
        // Calculate hours_remaining
        const totalTime = parseFloat(student.total_time || 0);
        const hoursRemaining = Math.max(0, hoursNeeded - totalTime);
        
        // Calculate today_class_p1 and today_class_p2 with priority
        let todayClassP1 = '-';
        let todayClassP2 = '-';
        
        const welcomeFormCompleted = student.welcome_form || false;
        const strenghtsfinderTestCompleted = student.strenghtsfinder_test || false;
        
        // Find empty lessons
        const emptyLessons = [];
        if (program.lessons_summary && program.lessons_summary.length > 0) {
          for (let i = 0; i < program.lessons_summary.length; i++) {
            const lessonSummary = program.lessons_summary[i];
            const studentLesson = studentLessonsMap[lessonSummary.code];
            const isEmpty = studentLesson && (!studentLesson.status || studentLesson.status.trim() === '');
            if (isEmpty) {
              emptyLessons.push(lessonSummary);
            }
          }
        }
        
        // Helper function to format lesson display
        function formatLessonDisplay(lesson) {
          if (lesson && lesson.nickname && lesson.nickname.trim() !== '') {
            return lesson.nickname.trim() + ' - ' + lesson.code;
          }
          return lesson ? lesson.code : '-';
        }
        
        // Prioridad 1: Welcome Form
        if (!welcomeFormCompleted) {
          todayClassP1 = 'Welcome Form';
          if (!strenghtsfinderTestCompleted) {
            todayClassP2 = 'Strenghtsfinder Test';
          } else if (emptyLessons.length > 0) {
            todayClassP2 = formatLessonDisplay(emptyLessons[0]);
          }
        } else if (!strenghtsfinderTestCompleted) {
          todayClassP1 = 'Strenghtsfinder Test';
          if (emptyLessons.length > 0) {
            todayClassP2 = formatLessonDisplay(emptyLessons[0]);
          }
        } else {
          if (emptyLessons.length > 0) {
            todayClassP1 = formatLessonDisplay(emptyLessons[0]);
            if (emptyLessons.length > 1) {
              todayClassP2 = formatLessonDisplay(emptyLessons[1]);
            }
          }
        }
        
        const rowData = [
          student.tutors_name || '',
          '',
          student.language ? student.language.name : '',
          student.student_name || '',
          currentPl,
          targetPl,
          parseFloat((student.raw_ttms || 0).toFixed(2)),
          (student.effective_time_percent || 0) / 100,
          parseFloat((student.effective_time || 0).toFixed(2)),
          parseFloat((student.lost_time || 0).toFixed(2)),
          parseFloat((student.present_time || 0).toFixed(2)),
          parseFloat((student.total_time || 0).toFixed(2)),
          (student.attendance || 0),
          student.total_mastered || 0,
          student.welcome_form ? 'Yes' : 'No',
          student.strenghtsfinder_test ? 'Yes' : 'No',
          previousGrades,
          currentGrade,
          completionPercent,
          '',
          parseFloat(hoursNeeded.toFixed(2)),
          parseFloat(hoursRemaining.toFixed(2)),
          todayClassP1,
          todayClassP2
        ];
        
        // Write static data (B-Y, 24 columns)
        const rowRange = sheet.getRange(dataRow, 2, 1, 24);
        rowRange.setValues([rowData]);
        rowRange.setFontFamily('Poppins');
        rowRange.setFontSize(10);
        rowRange.setBorder(true, true, true, true, true, true);
        
        // Restore note if it exists for this student
        const noteKey = program.program_id + '|' + student.student_name;
        if (notesMap[noteKey]) {
          const notesCell = sheet.getRange(dataRow, 3); // Column C (Notes)
          notesCell.setValue(notesMap[noteKey]);
        }
        
        // Center all content except Tutor Scheduled (B, 2) and Student Name (E, 5)
        for (let col = 3; col <= 25; col++) {
          if (col !== 5) {
            sheet.getRange(dataRow, col).setHorizontalAlignment('center');
          }
        }
        
        // Format numbers
        sheet.getRange(dataRow, 8).setNumberFormat('0.00'); // H: TTMS
        sheet.getRange(dataRow, 10).setNumberFormat('0.00'); // J: Effective Time
        sheet.getRange(dataRow, 11).setNumberFormat('0.00'); // K: Lost Time
        sheet.getRange(dataRow, 12).setNumberFormat('0.00'); // L: Present Time
        sheet.getRange(dataRow, 13).setNumberFormat('0.00'); // M: Total Time
        sheet.getRange(dataRow, 9).setNumberFormat('0.00%'); // I: Effective Time %
        sheet.getRange(dataRow, 14).setNumberFormat('0.00%'); // N: Attendance
        sheet.getRange(dataRow, 20).setNumberFormat('0.00%'); // T: Completion %
        sheet.getRange(dataRow, 22).setNumberFormat('0.00'); // V: Hours Needed
        sheet.getRange(dataRow, 23).setNumberFormat('0.00'); // W: Hours Remaining
        
        // Column U: Progress - use SPARKLINE
        try {
          const progressCell = sheet.getRange(dataRow, 21);
          const completionCell = sheet.getRange(dataRow, 20);
          const completionCellRef = completionCell.getA1Notation();
          progressCell.setFormula('=SPARKLINE(' + completionCellRef + ',{"charttype","bar";"max",1;"color1","#ff6d01"})');
        } catch (sparklineError) {
          Logger.log('Error creating sparkline in Progress: ' + sparklineError);
        }
        
        // Helper function to get background and text color based on band level
        function getBandLevelColors(bandLevel) {
          const band = bandLevel ? bandLevel.toString().trim() : '';
          switch(band) {
            case 'Did Not Meet Low': return { bg: '#ff0000', text: '#ffffff' };
            case 'Did Not Meet High': return { bg: '#cc0000', text: '#ffffff' };
            case 'Approaches Low': return { bg: '#9900ff', text: '#ffffff' };
            case 'Approaches High': return { bg: '#674ea7', text: '#ffffff' };
            case 'Meets': return { bg: '#3c78d8', text: '#ffffff' };
            case 'Masters': return { bg: '#6aa84f', text: '#ffffff' };
            default: return { bg: null, text: '#000000' };
          }
        }
        
        // Aplicar colores a Current Band Level (F, 6)
        const currentBandColors = getBandLevelColors(currentPl);
        const currentBandCell = sheet.getRange(dataRow, 6);
        if (currentBandColors.bg) {
          currentBandCell.setBackground(currentBandColors.bg);
          currentBandCell.setFontColor(currentBandColors.text);
        }
        
        // Aplicar colores a Target Band Level (G, 7)
        const targetBandColors = getBandLevelColors(targetPl);
        const targetBandCell = sheet.getRange(dataRow, 7);
        if (targetBandColors.bg) {
          targetBandCell.setBackground(targetBandColors.bg);
          targetBandCell.setFontColor(targetBandColors.text);
        }
        
        // Total Mastered Standards (O, 15): fondo #cb9e87
        sheet.getRange(dataRow, 15).setBackground('#cb9e87');
        
        // Welcome Form (P, 16): Yes = #d4edbc, No = #ffcfc9
        const welcomeFormCell = sheet.getRange(dataRow, 16);
        if (student.welcome_form) {
          welcomeFormCell.setBackground('#d4edbc');
          welcomeFormCell.setFontColor('#000000');
        } else {
          welcomeFormCell.setBackground('#ffcfc9');
          welcomeFormCell.setFontColor('#000000');
        }
        
        // Strenghtsfinder Test (Q, 17): Yes = #d4edbc, No = #ffcfc9
        const strenghtsfinderCell = sheet.getRange(dataRow, 17);
        if (student.strenghtsfinder_test) {
          strenghtsfinderCell.setBackground('#d4edbc');
          strenghtsfinderCell.setFontColor('#000000');
        } else {
          strenghtsfinderCell.setBackground('#ffcfc9');
          strenghtsfinderCell.setFontColor('#000000');
        }
        
        // Today's Class P1 (X, 24): fondo blanco, texto negro en negrita
        const p1DataCell = sheet.getRange(dataRow, 24);
        p1DataCell.setBackground('#ffffff');
        p1DataCell.setFontColor('#000000');
        p1DataCell.setFontWeight('bold');
        
        // Add link and note to P1 if it's a lesson
        if (todayClassP1 !== '-' && todayClassP1 !== 'Welcome Form' && todayClassP1 !== 'Strenghtsfinder Test') {
          let p1Lesson = null;
          if (emptyLessons.length > 0 && formatLessonDisplay(emptyLessons[0]) === todayClassP1) {
            p1Lesson = emptyLessons[0];
          } else {
            p1Lesson = program.lessons_summary.find(lesson => {
              const display = formatLessonDisplay(lesson);
              return display === todayClassP1 || lesson.code === todayClassP1;
            });
          }
          
          if (p1Lesson) {
            if (p1Lesson.material_link && p1Lesson.material_link.trim() !== '') {
              try {
                p1DataCell.setFormula('=HYPERLINK("' + p1Lesson.material_link.trim() + '","' + todayClassP1 + '")');
              } catch (e) {
                Logger.log('Error setting link in P1 for lesson: ' + e);
              }
            }
            
            if (p1Lesson.description && p1Lesson.description.trim() !== '') {
              try {
                p1DataCell.setNote(p1Lesson.description.trim());
              } catch (e) {
                Logger.log('Error setting note in P1 for lesson: ' + e);
              }
            }
          }
        }
        
        // Today's Class P2 (Y, 25): fondo blanco, texto negro en negrita
        const p2DataCell = sheet.getRange(dataRow, 25);
        p2DataCell.setBackground('#ffffff');
        p2DataCell.setFontColor('#000000');
        p2DataCell.setFontWeight('bold');
        
        // Add link and note to P2 if it's a lesson
        if (todayClassP2 !== '-' && todayClassP2 !== 'Welcome Form' && todayClassP2 !== 'Strenghtsfinder Test') {
          let p2Lesson = null;
          if (emptyLessons.length > 0) {
            if (formatLessonDisplay(emptyLessons[0]) === todayClassP2) {
              p2Lesson = emptyLessons[0];
            } else if (emptyLessons.length > 1 && formatLessonDisplay(emptyLessons[1]) === todayClassP2) {
              p2Lesson = emptyLessons[1];
            }
          }
          
          if (!p2Lesson) {
            p2Lesson = program.lessons_summary.find(lesson => {
              const display = formatLessonDisplay(lesson);
              return display === todayClassP2 || lesson.code === todayClassP2;
            });
          }
          
          if (p2Lesson) {
            if (p2Lesson.material_link && p2Lesson.material_link.trim() !== '') {
              try {
                p2DataCell.setFormula('=HYPERLINK("' + p2Lesson.material_link.trim() + '","' + todayClassP2 + '")');
              } catch (e) {
                Logger.log('Error setting link in P2 for lesson: ' + e);
              }
            }
            
            if (p2Lesson.description && p2Lesson.description.trim() !== '') {
              try {
                p2DataCell.setNote(p2Lesson.description.trim());
              } catch (e) {
                Logger.log('Error setting note in P2 for lesson: ' + e);
              }
            }
          }
        }
        
        // Dynamic columns (lesson status)
        if (program.lessons_summary.length > 0) {
          const lessonsStatusData = program.lessons_summary.map(lessonSummary => {
            if (studentLessonsMap[lessonSummary.code]) {
              const studentLesson = studentLessonsMap[lessonSummary.code];
              return studentLesson && studentLesson.status ? studentLesson.status : '';
            } else {
              return 'B';
            }
          });
          
          const lessonsRange = sheet.getRange(dataRow, lessonsStartCol, 1, lessonsStatusData.length);
          lessonsRange.setValues([lessonsStatusData]);
          lessonsRange.setFontFamily('Poppins');
          lessonsRange.setFontSize(10);
          lessonsRange.setFontWeight('bold');
          lessonsRange.setHorizontalAlignment('center');
          lessonsRange.setBorder(true, true, true, true, true, true);
          
          // Apply colors based on each lesson value, and add links and notes
          lessonsStatusData.forEach((status, index) => {
            const lessonCell = sheet.getRange(dataRow, lessonsStartCol + index);
            const statusStr = status ? status.toString().trim() : '';
            const lessonSummary = program.lessons_summary[index];
            
            // Apply colors based on status
            switch(statusStr) {
              case 'B':
                lessonCell.setBackground('#3d3d3d');
                lessonCell.setFontColor('#ffffff');
                break;
              case 'M':
                lessonCell.setBackground('#d4edbc');
                lessonCell.setFontColor('#3e7e4b');
                break;
              case '1R':
                lessonCell.setBackground('#ffe5a0');
                lessonCell.setFontColor('#473821');
                break;
              case '2R':
                lessonCell.setBackground('#bfe1f6');
                lessonCell.setFontColor('#0a53ae');
                break;
              case '3R':
                lessonCell.setBackground('#e6cff2');
                lessonCell.setFontColor('#5a3489');
                break;
              case 'S':
                lessonCell.setBackground('#5a3489');
                lessonCell.setFontColor('#ffc8aa');
                break;
              default:
                lessonCell.setBackground('#ffffff');
                lessonCell.setFontColor('#000000');
                break;
            }
            
            // Add link if it has valid material_link
            if (lessonSummary && lessonSummary.material_link && lessonSummary.material_link.trim() !== '') {
              try {
                lessonCell.setFormula('=HYPERLINK("' + lessonSummary.material_link.trim() + '","' + statusStr + '")');
              } catch (e) {
                Logger.log('Error setting link for lesson ' + lessonSummary.code + ': ' + e);
              }
            }
            
            // Add note (tooltip) if it has description
            if (lessonSummary && lessonSummary.description && lessonSummary.description.trim() !== '') {
              try {
                lessonCell.setNote(lessonSummary.description.trim());
              } catch (e) {
                Logger.log('Error setting note for lesson ' + lessonSummary.code + ': ' + e);
              }
            }
          });
        }
        
        // Columns after lessons
        const postLessonsData = [
          currentGradeCodesPlus2,
          teksNeeded,
          blockedCodes,
          masteredCode,
          completionPercent
        ];
        
        const postLessonsRange = sheet.getRange(dataRow, postLessonsStartCol, 1, postLessonsData.length);
        postLessonsRange.setValues([postLessonsData]);
        postLessonsRange.setFontFamily('Poppins');
        postLessonsRange.setFontSize(10);
        postLessonsRange.setHorizontalAlignment('center');
        postLessonsRange.setBorder(true, true, true, true, true, true);
        
        // Format last column (Completion %) as percentage
        sheet.getRange(dataRow, postLessonsStartCol + 4).setNumberFormat('0.00%');
        
        dataRow++;
      });
      
      // Update currentRow for next program (3 blank rows)
      currentRow = dataRow + 3;
      
      Logger.log('Program ' + program.program_id + ' generated, next row: ' + currentRow);
    });
    
    Logger.log('Spreadsheet updated successfully');
    
  } catch (error) {
    Logger.log('Error in updateSpreadsheet: ' + error);
    throw error;
  }
}

// ============================================
// AUXILIARY FUNCTIONS (copied from Code.gs)
// ============================================

function loadEvaluationsIndexUpdate(rubricsId, programIds, studentIds) {
  try {
    Logger.log('=== Loading evaluations index ===');
    
    if (rubricsId === 'TU_SPREADSHEET_RUBRICS_ID_AQUI' || !rubricsId) {
      Logger.log('SPREADSHEET_RUBRICS_ID not configured');
      return { evaluations: {}, tutors: {}, tests: {} };
    }
    
    const rubricsSS = SpreadsheetApp.openById(rubricsId);
    const summarySheet = rubricsSS.getSheetByName('Summary');
    
    Logger.log('Reading Summary data...');
    const summaryData = summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, 20).getValues();
    Logger.log('Total records in Summary: ' + summaryData.length);
    
    const evaluationsIndex = {};
    const tutorsIndex = {};
    const testsIndex = {};
    let indexedRecords = 0;
    
    summaryData.forEach(row => {
      const tutorName = row[4];
      const studentId = row[8];
      const programId = row[12];
      const lessonCode = row[18];
      const resultado = row[19];
      const testName = row[17];
      
      if (programIds.includes(programId) && studentIds.includes(studentId)) {
        if (lessonCode) {
          const evalKey = programId + '|' + studentId + '|' + lessonCode;
          if (!evaluationsIndex[evalKey]) {
            evaluationsIndex[evalKey] = [];
          }
          evaluationsIndex[evalKey].push(resultado);
          indexedRecords++;
        }
        
        if (tutorName) {
          const tutorKey = programId + '|' + studentId;
          if (!tutorsIndex[tutorKey]) {
            tutorsIndex[tutorKey] = new Set();
          }
          tutorsIndex[tutorKey].add(tutorName);
        }
        
        if (testName && resultado && resultado.toString().toLowerCase() === 'finished') {
          const testKey = programId + '|' + studentId;
          if (!testsIndex[testKey]) {
            testsIndex[testKey] = {
              welcome_form: false,
              strenghtsfinder_test: false
            };
          }
          
          const testNameStr = testName.toString().trim();
          if (testNameStr === 'Welcome Form') {
            testsIndex[testKey].welcome_form = true;
          } else if (testNameStr === 'StrenghtsFinder Test' || testNameStr === 'Strenghtsfinder Test') {
            testsIndex[testKey].strenghtsfinder_test = true;
          }
        }
      }
    });
    
    const tutorsArrayIndex = {};
    Object.keys(tutorsIndex).forEach(key => {
      tutorsArrayIndex[key] = Array.from(tutorsIndex[key]);
    });
    
    Logger.log('Relevant indexed records: ' + indexedRecords);
    Logger.log('Unique evaluation combinations: ' + Object.keys(evaluationsIndex).length);
    Logger.log('Unique tutor combinations: ' + Object.keys(tutorsArrayIndex).length);
    Logger.log('Unique test combinations: ' + Object.keys(testsIndex).length);
    
    return { evaluations: evaluationsIndex, tutors: tutorsArrayIndex, tests: testsIndex };
  } catch (error) {
    Logger.log('Error in loadEvaluationsIndexUpdate: ' + error);
    return { evaluations: {}, tutors: {}, tests: {} };
  }
}

function loadAttendanceIndexUpdate(attendanceId, programIds, studentNames) {
  try {
    Logger.log('=== Loading attendance index ===');
    
    if (attendanceId === 'TU_SPREADSHEET_ATTENDANCE_ID_AQUI' || !attendanceId) {
      Logger.log('SPREADSHEET_ATTENDANCE_ID not configured');
      return {};
    }
    
    const attendanceSS = SpreadsheetApp.openById(attendanceId);
    const attendanceSheet = attendanceSS.getSheetByName('Attendance');
    
    Logger.log('Reading Attendance data...');
    const attendanceData = attendanceSheet.getRange(2, 1, attendanceSheet.getLastRow() - 1, 13).getValues();
    Logger.log('Total records in Attendance: ' + attendanceData.length);
    
    const attendanceIndex = {};
    let indexedRecords = 0;
    
    attendanceData.forEach(row => {
      const studentName = row[0];
      const programId = row[1];
      
      if (programIds.includes(programId) && studentNames.includes(studentName)) {
        const key = programId + '|' + studentName;
        
        if (!attendanceIndex[key]) {
          attendanceIndex[key] = [];
        }
        
        attendanceIndex[key].push({
          subject: row[2],
          total_absent_hours: row[3],
          total_absent: row[4],
          total_sessions: row[5],
          total_present: row[6],
          total_lateness: row[7],
          total_present_hours: row[8],
          total_duration: row[9],
          attendance_percent: row[10],
          standards_mastered: row[11],
          ttms: row[12]
        });
        indexedRecords++;
      }
    });
    
    Logger.log('Indexed attendance records: ' + indexedRecords);
    Logger.log('Unique combinations (student+program): ' + Object.keys(attendanceIndex).length);
    
    return attendanceIndex;
  } catch (error) {
    Logger.log('Error in loadAttendanceIndexUpdate: ' + error);
    return {};
  }
}

function loadPrerequisitesIndexUpdate(ss) {
  try {
    Logger.log('=== Loading prerequisites index ===');
    
    const lessonPrereqSheet = ss.getSheetByName('lesson_prerequirements');
    const lessonPrereqData = lessonPrereqSheet.getRange(2, 1, lessonPrereqSheet.getLastRow() - 1, 4).getValues();
    
    Logger.log('Total records in lesson_prerequirements: ' + lessonPrereqData.length);
    
    const prerequisitesMap = {};
    let indexedRecords = 0;
    
    lessonPrereqData.forEach(row => {
      const lessonId = row[0];
      const prereqId = row[2];
      
      if (lessonId && prereqId) {
        if (!prerequisitesMap[lessonId]) {
          prerequisitesMap[lessonId] = [];
        }
        if (!prerequisitesMap[lessonId].includes(prereqId)) {
          prerequisitesMap[lessonId].push(prereqId);
          indexedRecords++;
        }
      }
    });
    
    Logger.log('Indexed records: ' + indexedRecords);
    Logger.log('Unique lessons with prerequisites: ' + Object.keys(prerequisitesMap).length);
    
    return prerequisitesMap;
  } catch (error) {
    Logger.log('Error in loadPrerequisitesIndexUpdate: ' + error);
    return {};
  }
}

function getLessonStatusFromIndexUpdate(evaluationsIndex, programId, studentId, lessonCode) {
  try {
    const key = programId + '|' + studentId + '|' + lessonCode;
    const results = evaluationsIndex.evaluations[key];
    
    if (!results || results.length === 0) {
      return null;
    }
    
    const hasMastered = results.some(result => result === 'Mastered');
    
    if (hasMastered) {
      return 'M';
    }
    
    const count = results.length;
    if (count === 1) return '1R';
    if (count === 2) return '2R';
    if (count === 3) return '3R';
    return 'S';
    
  } catch (error) {
    Logger.log('Error in getLessonStatusFromIndexUpdate: ' + error);
    return null;
  }
}

function getTutorsFromIndexUpdate(tutorsIndex, programId, studentId) {
  try {
    const key = programId + '|' + studentId;
    const tutors = tutorsIndex.tutors[key];
    
    if (!tutors || tutors.length === 0) {
      return '';
    }
    
    return tutors.join(', ');
  } catch (error) {
    Logger.log('Error in getTutorsFromIndexUpdate: ' + error);
    return '';
  }
}

function getAccountabilityInformationUpdate(students, subjectName, api, token) {
  try {
    Logger.log('=== Obteniendo accountability information ===');
    
    if (api === 'TU_ACCOUNTABILITY_API_URL_AQUI' || token === 'TU_ACCOUNTABILITY_API_TOKEN_AQUI' || !api || !token) {
      Logger.log('ACCOUNTABILITY_INFORMATION_API no configurada');
      return {};
    }
    
    const localIds = students
      .map(s => s.local_id)
      .filter(id => id && id !== '');
    
    if (localIds.length === 0) {
      Logger.log('No valid local_ids to query');
      return {};
    }
    
    Logger.log('Local IDs to query: ' + localIds.length);
    Logger.log('Subject: ' + subjectName);
    
    const payload = {
      localIds: localIds,
      subject: subjectName.toLowerCase()
    };
    
    const options = {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + token
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
    
    Logger.log('Llamando a API de accountability...');
    
    const response = UrlFetchApp.fetch(api, options);
    const responseCode = response.getResponseCode();
    
    Logger.log('Response code: ' + responseCode);
    
    if (responseCode === 200) {
      const accountabilityData = JSON.parse(response.getContentText());
      Logger.log('Accountability data obtained: ' + Object.keys(accountabilityData).length + ' records');
      return accountabilityData;
    } else {
      Logger.log('Error in accountability API: ' + response.getContentText());
      return {};
    }
    
  } catch (error) {
    Logger.log('Error in getAccountabilityInformationUpdate: ' + error);
    return {};
  }
}

function calculateAttendanceMetricsUpdate(attendanceIndex, programId, studentName, totalMastered) {
  try {
    const key = programId + '|' + studentName;
    const records = attendanceIndex[key];
    
    if (!records || records.length === 0) {
      return {
        effective_time: 0,
        lost_time: 0,
        present_time: 0,
        total_time: 0,
        attendance: 0,
        effective_time_percent: 0,
        raw_ttms: 0
      };
    }
    
    let effectiveTime = 0;
    let totalAbsentHours = 0;
    let totalLateness = 0;
    let presentTime = 0;
    let attendance = 0;
    
    records.forEach(record => {
      effectiveTime += record.total_duration || 0;
      totalAbsentHours += record.total_absent_hours || 0;
      totalLateness += record.total_lateness || 0;
      presentTime += record.total_present_hours || 0;
      
      if (attendance === 0 && record.attendance_percent) {
        attendance = record.attendance_percent;
      }
    });
    
    const lostTime = totalAbsentHours + totalLateness;
    const totalTime = lostTime + presentTime;
    const effectiveTimePercent = presentTime > 0 ? (effectiveTime / presentTime) * 100 : 0;
    const rawTTMS = totalMastered > 0 ? effectiveTime / totalMastered : 0;
    
    return {
      effective_time: effectiveTime,
      lost_time: lostTime,
      present_time: presentTime,
      total_time: totalTime,
      attendance: attendance,
      effective_time_percent: effectiveTimePercent,
      raw_ttms: rawTTMS
    };
  } catch (error) {
    Logger.log('Error in calculateAttendanceMetricsUpdate: ' + error);
    return {
      effective_time: 0,
      lost_time: 0,
      present_time: 0,
      total_time: 0,
      attendance: 0,
      effective_time_percent: 0,
      raw_ttms: 0
    };
  }
}

function getLessonsByStudentAndProgramUpdate(ss, programId, studentId, evaluationsIndex, prerequisitesIndex) {
  try {
    const lessonCodesSheet = ss.getSheetByName('lesson_codes');
    const lessonCodesData = lessonCodesSheet.getRange(2, 1, lessonCodesSheet.getLastRow() - 1, 5).getValues();
    
    const lessonIds = lessonCodesData
      .filter(row => row[0] == programId && row[2] == studentId)
      .map(row => row[4])
      .filter(id => id);
    
    if (lessonIds.length === 0) {
      return [];
    }
    
    const lessonSheet = ss.getSheetByName('lesson');
    const lessonData = lessonSheet.getRange(2, 1, lessonSheet.getLastRow() - 1, 9).getValues();
    
    const lessons = lessonData
      .filter(row => lessonIds.includes(row[0]))
      .map(row => ({
        lesson_id: row[0],
        curriculum_subject_id: row[1],
        grade_id: row[3],
        code: row[4],
        order: row[5],
        material_link: row[6] || '',
        nickname: row[7] || '',
        description: row[8] || ''
      }));
    
    const lessonsWithStatusAndPrereqs = lessons.map(lesson => {
      const status = getLessonStatusFromIndexUpdate(evaluationsIndex, programId, studentId, lesson.code);
      const prerequirements = prerequisitesIndex[lesson.lesson_id] || [];
      
      return {
        ...lesson,
        status: status,
        prerequirements: prerequirements
      };
    });
    
    return lessonsWithStatusAndPrereqs;
  } catch (error) {
    Logger.log('Error in getLessonsByStudentAndProgramUpdate: ' + error);
    return [];
  }
}

function orderStudentLessonsUpdate(ss, lessons, currentGradeId) {
  try {
    if (!lessons || lessons.length === 0) {
      return [];
    }
    
    const gradeSheet = ss.getSheetByName('grade');
    const gradeData = gradeSheet.getRange(2, 1, gradeSheet.getLastRow() - 1, 4).getValues();
    
    const gradeOrderMap = {};
    gradeData.forEach(row => {
      gradeOrderMap[row[0]] = row[3];
    });
    
    const prerequisitesMap = {};
    lessons.forEach(lesson => {
      if (lesson.prerequirements && lesson.prerequirements.length > 0) {
        prerequisitesMap[lesson.lesson_id] = lesson.prerequirements;
      }
    });
    
    const lessonsMap = {};
    lessons.forEach(lesson => {
      lessonsMap[lesson.lesson_id] = lesson;
    });
    
    const currentGradeLessons = lessons
      .filter(lesson => lesson.grade_id == currentGradeId)
      .sort((a, b) => (a.order || 0) - (b.order || 0));
    
    function insertWithPrereqs(lessonId, orderedList, visited = new Set()) {
      if (visited.has(lessonId) || !lessonsMap[lessonId]) {
        return;
      }
      visited.add(lessonId);
      
      const prereqs = prerequisitesMap[lessonId] || [];
      const prereqsWithOrder = prereqs
        .filter(prereqId => lessonsMap[prereqId])
        .map(prereqId => ({
          id: prereqId,
          lesson: lessonsMap[prereqId],
          gradeOrder: gradeOrderMap[lessonsMap[prereqId].grade_id] || 999
        }))
        .sort((a, b) => {
          if (a.gradeOrder !== b.gradeOrder) return a.gradeOrder - b.gradeOrder;
          return (a.lesson.order || 0) - (b.lesson.order || 0);
        });
      
      prereqsWithOrder.forEach(prereq => {
        insertWithPrereqs(prereq.id, orderedList, visited);
      });
      
      if (!orderedList.some(l => l.lesson_id === lessonId)) {
        orderedList.push(lessonsMap[lessonId]);
      }
    }
    
    const orderedLessons = [];
    const globalVisited = new Set();
    
    currentGradeLessons.forEach(lesson => {
      insertWithPrereqs(lesson.lesson_id, orderedLessons, globalVisited);
    });
    
    lessons.forEach(lesson => {
      if (!globalVisited.has(lesson.lesson_id)) {
        orderedLessons.push(lesson);
      }
    });
    
    return orderedLessons;
  } catch (error) {
    Logger.log('Error in orderStudentLessonsUpdate: ' + error);
    return lessons;
  }
}

function getStudentsByProgramUpdate(ss, programId, gradeId, evaluationsIndex, attendanceIndex, prerequisitesIndex) {
  try {
    Logger.log('=== Obteniendo students del program: ' + programId + ' (Grade: ' + gradeId + ') ===');
    
    const groupSheet = ss.getSheetByName('group');
    const groupData = groupSheet.getRange(2, 1, groupSheet.getLastRow() - 1, 3).getValues();
    
    const groupIds = groupData
      .filter(row => row[1] == programId && row[2] == gradeId)
      .map(row => row[0])
      .filter(id => id);
    
    Logger.log('Groups found (filtered by grade): ' + groupIds.length);
    
    if (groupIds.length === 0) {
      return [];
    }
    
    const scheduleSheet = ss.getSheetByName('schedule');
    const scheduleData = scheduleSheet.getRange(2, 1, scheduleSheet.getLastRow() - 1, 2).getValues();
    
    const scheduleIds = scheduleData
      .filter(row => groupIds.includes(row[1]))
      .map(row => row[0])
      .filter(id => id);
    
    Logger.log('Schedules found: ' + scheduleIds.length);
    
    if (scheduleIds.length === 0) {
      return [];
    }
    
    const assignmentSheet = ss.getSheetByName('assignment');
    const assignmentData = assignmentSheet.getRange(2, 1, assignmentSheet.getLastRow() - 1, 3).getValues();
    
    const studentIds = assignmentData
      .filter(row => scheduleIds.includes(row[1]))
      .map(row => row[2])
      .filter(id => id);
    
    Logger.log('Student IDs found (with duplicates): ' + studentIds.length);
    
    const uniqueStudentIds = [...new Set(studentIds)];
    
    Logger.log('Unique student IDs: ' + uniqueStudentIds.length);
    
    if (uniqueStudentIds.length === 0) {
      return [];
    }
    
    const studentSheet = ss.getSheetByName('student');
    const studentData = studentSheet.getRange(2, 1, studentSheet.getLastRow() - 1, 13).getValues();
    
    const students = studentData
      .filter(row => uniqueStudentIds.includes(row[0]))
      .map(row => ({
        student_id: row[0],
        school_id: row[1],
        grade_id: row[2],
        language_id: row[3],
        name: row[4],
        gender: row[5],
        email: row[6],
        meet_link: row[7],
        local_id: row[8],
        student_name: row[9],
        student_code: row[10],
        school_name: row[11],
        grade: row[12]
      }));
    
    Logger.log('Complete students found: ' + students.length);
    
    const languageSheet = ss.getSheetByName('language');
    const languageData = languageSheet.getRange(2, 1, languageSheet.getLastRow() - 1, 3).getValues();
    
    const languageMap = {};
    languageData.forEach(row => {
      if (row[0]) {
        languageMap[row[0]] = {
          name: row[1],
          code: row[2]
        };
      }
    });
    
    const studentsWithLessons = students.map(student => {
      const lessons = getLessonsByStudentAndProgramUpdate(ss, programId, student.student_id, evaluationsIndex, prerequisitesIndex);
      
      const orderedLessons = orderStudentLessonsUpdate(ss, lessons, gradeId);
      
      const totalMastered = orderedLessons.filter(lesson => lesson.status === 'M').length;
      
      const notMasteredLessons = orderedLessons.filter(lesson => !lesson.status || lesson.status !== 'M');
      const todayClassP1 = notMasteredLessons.length > 0 ? notMasteredLessons[0].code : '-';
      const todayClassP2 = notMasteredLessons.length > 1 ? notMasteredLessons[1].code : '-';
      
      const attendanceMetrics = calculateAttendanceMetricsUpdate(attendanceIndex, programId, student.student_name, totalMastered);
      
      const tutorsName = getTutorsFromIndexUpdate(evaluationsIndex, programId, student.student_id);
      
      const language = languageMap[student.language_id] || { name: '', code: '' };
      
      const testKey = programId + '|' + student.student_id;
      const testsData = evaluationsIndex.tests && evaluationsIndex.tests[testKey] ? evaluationsIndex.tests[testKey] : { welcome_form: false, strenghtsfinder_test: false };
      
      Logger.log('Student ' + student.student_id + ' - Lessons: ' + orderedLessons.length + ', Mastered: ' + totalMastered + ', P1: ' + todayClassP1 + ', P2: ' + todayClassP2 + ', Tutors: ' + tutorsName + ', Language: ' + language.code);
      
      return {
        ...student,
        language: language,
        lessons: orderedLessons,
        total_mastered: totalMastered,
        today_class_p1: todayClassP1,
        today_class_p2: todayClassP2,
        tutors_name: tutorsName,
        welcome_form: testsData.welcome_form || false,
        strenghtsfinder_test: testsData.strenghtsfinder_test || false,
        ...attendanceMetrics
      };
    });
    
    return studentsWithLessons;
  } catch (error) {
    Logger.log('Error in getStudentsByProgramUpdate: ' + error);
    return [];
  }
}

function calculateProgramSummaryUpdate(students) {
  try {
    if (!students || students.length === 0) {
      return {
        ttms: { avg: 0, min: 0, total: 0 },
        attendance: { avg: 0, min: 0, total: 0 },
        standards: { avg: 0, min: 0, total: 0 },
        time_in_session: { avg: 0, min: 0, total: 0 },
        total_time: { avg: 0, min: 0, total: 0 }
      };
    }
    
    const rawTTMSValues = students.map(s => s.raw_ttms || 0).filter(v => v > 0);
    const attendanceValues = students.map(s => s.attendance || 0).filter(v => v > 0);
    const standardsValues = students.map(s => s.total_mastered || 0);
    const timeInSessionValues = students.map(s => s.effective_time || 0);
    const totalTimeValues = students.map(s => s.total_time || 0);
    
    const avg = (arr) => arr.length > 0 ? arr.reduce((a, b) => a + b, 0) / arr.length : 0;
    const min = (arr) => arr.length > 0 ? Math.min(...arr) : 0;
    const sum = (arr) => arr.reduce((a, b) => a + b, 0);
    
    const ttmsAvg = avg(rawTTMSValues);
    const ttmsMin = min(rawTTMSValues);
    
    const attendanceAvg = avg(attendanceValues);
    const attendanceMin = min(attendanceValues);
    
    const standardsAvg = avg(standardsValues);
    const standardsMin = min(standardsValues);
    const standardsTotal = sum(standardsValues);
    
    const timeInSessionAvg = avg(timeInSessionValues);
    const timeInSessionMin = min(timeInSessionValues);
    const timeInSessionTotal = sum(timeInSessionValues);
    
    const totalTimeAvg = avg(totalTimeValues);
    const totalTimeMin = min(totalTimeValues);
    const totalTimeTotal = sum(totalTimeValues);
    
    return {
      ttms: {
        avg: ttmsAvg,
        min: ttmsMin,
        total: ttmsAvg
      },
      attendance: {
        avg: attendanceAvg,
        min: attendanceMin,
        total: attendanceAvg
      },
      standards: {
        avg: standardsAvg,
        min: standardsMin,
        total: standardsTotal
      },
      time_in_session: {
        avg: timeInSessionAvg,
        min: timeInSessionMin,
        total: timeInSessionTotal
      },
      total_time: {
        avg: totalTimeAvg,
        min: totalTimeMin,
        total: totalTimeTotal
      }
    };
  } catch (error) {
    Logger.log('Error in calculateProgramSummaryUpdate: ' + error);
    return {
      ttms: { avg: 0, min: 0, total: 0 },
      attendance: { avg: 0, min: 0, total: 0 },
      standards: { avg: 0, min: 0, total: 0 },
      time_in_session: { avg: 0, min: 0, total: 0 },
      total_time: { avg: 0, min: 0, total: 0 }
    };
  }
}

function getOrderedLessonsSummaryUpdate(ss, programId, students, currentGradeId, prerequisitesIndex) {
  try {
    Logger.log('=== Generando resumen ordenado de lessons del program: ' + programId + ' ===');
    
    const allLessonsMap = {};
    students.forEach(student => {
      if (student.lessons && student.lessons.length > 0) {
        student.lessons.forEach(lesson => {
          if (!allLessonsMap[lesson.lesson_id]) {
            allLessonsMap[lesson.lesson_id] = lesson;
          }
        });
      }
    });
    
    const allLessons = Object.values(allLessonsMap);
    Logger.log('Total unique lessons: ' + allLessons.length);
    
    if (allLessons.length === 0) {
      return [];
    }
    
    const gradeSheet = ss.getSheetByName('grade');
    const gradeData = gradeSheet.getRange(2, 1, gradeSheet.getLastRow() - 1, 4).getValues();
    
    const gradeOrderMap = {};
    gradeData.forEach(row => {
      gradeOrderMap[row[0]] = row[3];
    });
    
    let gradeNumber = '';
    if (currentGradeId.includes('_')) {
      gradeNumber = currentGradeId.split('_')[1];
    } else if (currentGradeId.includes('th') || currentGradeId.includes('rd') || currentGradeId.includes('nd') || currentGradeId.includes('st')) {
      gradeNumber = currentGradeId.replace(/\D/g, '');
    } else {
      gradeNumber = currentGradeId.replace(/\D/g, '');
    }
    
    Logger.log('Extracted grade number: ' + gradeNumber + ' (from ' + currentGradeId + ')');
    
    const currentGradeLessons = allLessons
      .filter(lesson => {
        return lesson.code && lesson.code.startsWith(gradeNumber + '.');
      })
      .sort((a, b) => (a.order || 0) - (b.order || 0));
    
    Logger.log('Lessons del grade actual (code empieza con "' + gradeNumber + '."): ' + currentGradeLessons.length);
    Logger.log('Lessons del grade actual codes: ' + currentGradeLessons.map(l => l.code).join(', '));
    
    const lessonsMap = {};
    allLessons.forEach(lesson => {
      lessonsMap[lesson.lesson_id] = lesson;
    });
    
    function getAllPrerequirements(lessonId, visited = new Set(), allPrereqs = [], isRoot = true) {
      if (!lessonsMap[lessonId]) {
        return allPrereqs;
      }
      
      if (!isRoot) {
        if (visited.has(lessonId)) {
          return allPrereqs;
        }
        visited.add(lessonId);
      }
      
      const lesson = lessonsMap[lessonId];
      const prereqs = lesson.prerequirements || [];
      
      prereqs.forEach(prereqId => {
        if (!allPrereqs.includes(prereqId) && lessonsMap[prereqId]) {
          allPrereqs.push(prereqId);
          getAllPrerequirements(prereqId, visited, allPrereqs, false);
        }
      });
      
      return allPrereqs;
    }
    
    function insertLessonWithPrereqs(lessonId, orderedList, visited = new Set()) {
      if (visited.has(lessonId) || !lessonsMap[lessonId]) {
        return;
      }
      visited.add(lessonId);
      
      const currentLesson = lessonsMap[lessonId];
      const prereqs = currentLesson.prerequirements || [];
      
      Logger.log('Procesando lesson: ' + currentLesson.code + ' (ID: ' + lessonId + '), Prerequisites: ' + prereqs.length);
      
      const allPrereqs = getAllPrerequirements(lessonId, new Set(), [], true);
      
      const prereqsWithOrder = allPrereqs
        .filter(prereqId => lessonsMap[prereqId])
        .map(prereqId => ({
          id: prereqId,
          lesson: lessonsMap[prereqId],
          gradeOrder: gradeOrderMap[lessonsMap[prereqId].grade_id] || 999
        }))
        .sort((a, b) => {
          if (a.gradeOrder !== b.gradeOrder) {
            return a.gradeOrder - b.gradeOrder;
          }
          return (a.lesson.order || 0) - (b.lesson.order || 0);
        });
      
      prereqsWithOrder.forEach(prereq => {
        insertLessonWithPrereqs(prereq.id, orderedList, visited);
      });
      
      if (!orderedList.some(l => l.lesson_id === lessonId)) {
        orderedList.push(currentLesson);
        Logger.log('Inserted at position ' + orderedList.length + ': ' + currentLesson.code);
      }
    }
    
    const orderedLessons = [];
    const globalVisited = new Set();
    
    currentGradeLessons.forEach(lesson => {
      insertLessonWithPrereqs(lesson.lesson_id, orderedLessons, globalVisited);
    });
    
    allLessons.forEach(lesson => {
      if (!globalVisited.has(lesson.lesson_id)) {
        orderedLessons.push(lesson);
      }
    });
    
    Logger.log('Lessons totales en orden: ' + orderedLessons.length);
    
    const first10 = orderedLessons.slice(0, 10).map(l => l.code + ' (' + l.grade_id + ')').join(', ');
    Logger.log('Primeros 10 lessons ordenados: ' + first10);
    
    const lessonsWithSequentialOrder = orderedLessons.map((lesson, index) => ({
      order: index + 1,
      ...lesson
    }));
    
    return lessonsWithSequentialOrder;
    
  } catch (error) {
    Logger.log('Error in getOrderedLessonsSummaryUpdate: ' + error);
    return [];
  }
}
