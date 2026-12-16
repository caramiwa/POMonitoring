function updatePO2026_FromMonitoring() {
  const sourceSpreadsheetId = '1xb76Hf1uV600UyCIuev1iBupolLWR9V2KVx9FffK3SU';
  const sourceSheetName = 'Data List';
  const targetSheetName = 'TRIAL';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(targetSheetName);

  const columnMapping = {
    'DATE PREPARED':'DATE PREPARED (PO)',
    'CAF NUMBER': 'CAF NO.',
    'PO. NO.': 'PO NO.',
    'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
    'AMOUNT': 'PO TOTAL COST',
    'PR NO.': 'PR NO.',
    'AREA': 'END-USER',
    'SUPPLIER': 'SUPPLIER',
    'METHOD': 'PROCUREMENT METHOD PO',
    'BID NO': 'PROJECT ID',
    'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
    'FUND SOURCE': 'SOURCE OF FUNDS'
  };

  const getColIndex = (header, name) =>
    header.findIndex(h => h && h.toString().trim().toUpperCase() === name.toUpperCase());

  /* ---------- LOAD SOURCE ---------- */
  const sourceSheet = SpreadsheetApp
    .openById(sourceSpreadsheetId)
    .getSheetByName(sourceSheetName);

  const sourceData = sourceSheet.getDataRange().getValues();
  const sourceHeader = sourceData[0];
  const sourceRows = sourceData.slice(1);

  const sourcePoCol = getColIndex(sourceHeader, 'PO NO.');
  const sourceStatusCol = getColIndex(sourceHeader, 'STATUS');

  /* ---------- LOAD TARGET ---------- */
  const targetData = targetSheet.getDataRange().getValues();
  const targetHeader = targetData[0];
  const targetRows = targetData.slice(1);

  const targetPoCol = getColIndex(targetHeader, 'PO. NO.');

  /* ---------- BUILD TARGET PO SET ---------- */
  const existingTargetPOs = new Set(
    targetRows
      .map(r => r[targetPoCol])
      .filter(v => v)
      .map(v => v.toString().trim().toUpperCase())
  );

  /* ---------- GROUP SOURCE BY PO ---------- */
  const sourceByPO = new Map();

  sourceRows.forEach(row => {
    const status = row[sourceStatusCol]?.toString().trim();
    const poRaw = row[sourcePoCol];
    if (!poRaw || status !== 'Purchase Order') return;

    const poKey = poRaw.toString().trim().toUpperCase();
    if (!sourceByPO.has(poKey)) sourceByPO.set(poKey, []);
    sourceByPO.get(poKey).push(row);
  });

  /* ---------- APPEND NEW POs ---------- */
  const rowsToAppend = [];
  let appendCount = 0;

  sourceByPO.forEach((rows, poKey) => {
    if (existingTargetPOs.has(poKey)) return;

    const newRow = Array(targetHeader.length).fill('');

    for (const targetColName in columnMapping) {
      const sourceColName = columnMapping[targetColName];
      const tCol = getColIndex(targetHeader, targetColName);
      const sCol = getColIndex(sourceHeader, sourceColName);
      if (tCol === -1 || sCol === -1) continue;

      if (targetColName === 'AMOUNT') {
        newRow[tCol] = rows.reduce(
          (sum, r) => sum + (parseFloat(r[sCol]) || 0),
          0
        );
      } else {
        const values = [...new Set(rows.map(r => r[sCol]).filter(v => v))];
        newRow[tCol] = values.join(', ');
      }
    }

    rowsToAppend.push(newRow);
    appendCount++;
  });

  if (rowsToAppend.length) {
    targetSheet
      .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
      .setValues(rowsToAppend);
  }

  /* ---------- UPDATE EXISTING TARGET ROWS ---------- */
  let updateCount = 0;

  targetRows.forEach((targetRow, i) => {
    const poRaw = targetRow[targetPoCol];
    if (!poRaw) return;

    const poKey = poRaw.toString().trim().toUpperCase();
    if (!sourceByPO.has(poKey)) return;

    const sourceGroup = sourceByPO.get(poKey);
    let updated = false;

    for (const targetColName in columnMapping) {
      const sourceColName = columnMapping[targetColName];
      const tCol = getColIndex(targetHeader, targetColName);
      const sCol = getColIndex(sourceHeader, sourceColName);
      if (tCol === -1 || sCol === -1) continue;

      let newValue = '';
      if (targetColName === 'AMOUNT') {
        newValue = sourceGroup.reduce(
          (sum, r) => sum + (parseFloat(r[sCol]) || 0),
          0
        );
      } else {
        const values = [...new Set(sourceGroup.map(r => r[sCol]).filter(v => v))];
        newValue = values.join(', ');
      }

      if (targetRow[tCol] !== newValue) {
        targetRow[tCol] = newValue;
        updated = true;
      }
    }

    if (updated) {
      targetSheet
        .getRange(i + 2, 1, 1, targetRow.length)
        .setValues([targetRow]);
      updateCount++;
    }
  });

  /* ---------- LOGGING ---------- */
  Logger.log(`Rows appended successfully: ${appendCount}`);
  Logger.log(`Rows updated successfully: ${updateCount}`);

  if (appendCount === 0) {
    Logger.log('No new POs to append.');
  }

  SpreadsheetApp.flush();
}

// function updatePO2025_FromMonitoring() {
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheetName = 'PO 2025';

//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const targetSheet = ss.getSheetByName(targetSheetName);

//   const columnMapping = {
//     'DATE PREPARED':'DATE PREPARED (PO)',
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   const getColIndex = (header, name) =>
//     header.findIndex(h => h && h.toString().trim().toUpperCase() === name.toUpperCase());

//   /* ---------- LOAD SOURCE ---------- */
//   const sourceSheet = SpreadsheetApp
//     .openById(sourceSpreadsheetId)
//     .getSheetByName(sourceSheetName);

//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   const sourcePoCol = getColIndex(sourceHeader, 'PO NO.');
//   const sourceStatusCol = getColIndex(sourceHeader, 'STATUS');

//   /* ---------- LOAD TARGET ---------- */
//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const targetRows = targetData.slice(1);

//   const targetPoCol = getColIndex(targetHeader, 'PO. NO.');

//   /* ---------- BUILD TARGET PO SET ---------- */
//   const existingTargetPOs = new Set(
//     targetRows
//       .map(r => r[targetPoCol])
//       .filter(v => v)
//       .map(v => v.toString().trim().toUpperCase())
//   );

//   /* ---------- GROUP SOURCE BY PO ---------- */
//   const sourceByPO = new Map();

//   sourceRows.forEach(row => {
//     const status = row[sourceStatusCol]?.toString().trim();
//     const poRaw = row[sourcePoCol];
//     if (!poRaw || status !== 'Purchase Order') return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) sourceByPO.set(poKey, []);
//     sourceByPO.get(poKey).push(row);
//   });

//   /* ---------- APPEND NEW POs ---------- */
//   const rowsToAppend = [];
//   let appendCount = 0;

//   sourceByPO.forEach((rows, poKey) => {
//     if (existingTargetPOs.has(poKey)) return;

//     const newRow = Array(targetHeader.length).fill('');

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       if (targetColName === 'AMOUNT') {
//         newRow[tCol] = rows.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(rows.map(r => r[sCol]).filter(v => v))];
//         newRow[tCol] = values.join(', ');
//       }
//     }

//     rowsToAppend.push(newRow);
//     appendCount++;
//   });

//   if (rowsToAppend.length) {
//     targetSheet
//       .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
//       .setValues(rowsToAppend);
//   }

//   /* ---------- UPDATE EXISTING TARGET ROWS ---------- */
//   let updateCount = 0;

//   targetRows.forEach((targetRow, i) => {
//     const poRaw = targetRow[targetPoCol];
//     if (!poRaw) return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) return;

//     const sourceGroup = sourceByPO.get(poKey);
//     let updated = false;

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       let newValue = '';
//       if (targetColName === 'AMOUNT') {
//         newValue = sourceGroup.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(sourceGroup.map(r => r[sCol]).filter(v => v))];
//         newValue = values.join(', ');
//       }

//       if (targetRow[tCol] !== newValue) {
//         targetRow[tCol] = newValue;
//         updated = true;
//       }
//     }

//     if (updated) {
//       targetSheet
//         .getRange(i + 2, 1, 1, targetRow.length)
//         .setValues([targetRow]);
//       updateCount++;
//     }
//   });

//   /* ---------- LOGGING ---------- */
//   Logger.log(`Rows appended successfully: ${appendCount}`);
//   Logger.log(`Rows updated successfully: ${updateCount}`);

//   if (appendCount === 0) {
//     Logger.log('No new POs to append.');
//   }

//   SpreadsheetApp.flush();
// }

// function updateTargetFromMonitoring(forceRefresh = false) {
//   // --- CONFIGURATION ---
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

//   // --- MAPPED COLUMNS ---
//   const columnMapping = {
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'BID MONTH': 'POSTING DATE',
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   const manualColumns = ['DATE PREPARED MM-DD', 'RECEIVED BY', 'DATE RECEIVED MM-DD', 
//                          'RECEIVED BY2', 'DATE RECEIVED3 MM-DD', 'DATE RETRIEVED MM-DD',
//                          'REMARKS', 'COA TRANSMITTAL', 'SCAN COPY', 'NAS'];

//   // --- OPEN SOURCE SHEET ---
//   const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName(sourceSheetName);
//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   // --- OPEN TARGET SHEET ---
//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const targetRows = targetData.slice(1);

//   // --- HELPERS ---
//   const getColIndex = (headerRow, colName) => 
//     headerRow.findIndex(h => h && h.toString().trim().toUpperCase() === colName.toUpperCase());

//   // --- Helper: Extract BID MONTH from PROJECT ID ---
//   const extractBidMonth = (projectId) => {
//     if (!projectId) return '';
//     const idStr = projectId.toString().trim();

//     const dashMatch = idStr.match(/\((?:[A-Z]+-)?(\d{2})-/);
//     if (dashMatch) {
//       const monthNum = parseInt(dashMatch[1], 10);
//       return monthNum >= 1 && monthNum <= 12
//         ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' })
//         : '';
//     }

//     const compactMatch = idStr.match(/^(\d{2})(\d{2})-/);
//     if (compactMatch) {
//       const monthNum = parseInt(compactMatch[2], 10);
//       return monthNum >= 1 && monthNum <= 12
//         ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' })
//         : '';
//     }

//     return '';
//   };

//   // --- Map target PO No. column ---
//   const targetPoCol = getColIndex(targetHeader, 'PO. NO.');
//   const sourcePoIndex = getColIndex(sourceHeader, 'PO NO.');

//   // --- Collect missing PO NOs ---
//   const missingPoNos = [];
//   const missingPoSet = new Set();
//   const missingRows = [];

//   // --- MAIN LOOP ---
//   targetRows.forEach((targetRow, rowIndex) => {
//     const poNoRaw = targetRow[targetPoCol];
//     const poKey = (poNoRaw == null) ? '' : poNoRaw.toString().trim();
//     if (!poKey) return;

//     const matchingSourceRows = sourceRows.filter(srcRow => {
//       const v = srcRow[sourcePoIndex];
//       return v != null && v.toString().trim() === poKey;
//     });

//     const poCell = targetSheet.getRange(rowIndex + 2, targetPoCol + 1);

//     if (matchingSourceRows.length === 0) {
//       // --- Highlight PO NO if not found in source ---
//       poCell.setBackground("#ffafcc");

//       // Track missing POs
//       if (!missingPoSet.has(poKey)) {
//         missingPoSet.add(poKey);
//         missingPoNos.push(poKey);
//         missingRows.push(rowIndex + 2); // 1-indexed row
//         Logger.log(`Missing PO NO detected: ${poKey} (row ${rowIndex + 2})`);
//       }
//     } else {
//       poCell.setBackground(null);

//       // --- Process mapped columns only if PO NO exists ---
//       for (let targetColName in columnMapping) {
//         const sourceColName = columnMapping[targetColName];
//         const targetCol = getColIndex(targetHeader, targetColName);
//         const sourceCol = getColIndex(sourceHeader, sourceColName);
//         if (targetCol === -1 || sourceCol === -1) continue;

//         let newValue = '';
//         if (targetColName === 'AMOUNT') {
//           newValue = matchingSourceRows.reduce((sum, r) => sum + (parseFloat(r[sourceCol]) || 0), 0);
//         } else if (targetColName === 'BID MONTH') {
//           const projectId = matchingSourceRows[0][getColIndex(sourceHeader, 'PROJECT ID')];
//           newValue = extractBidMonth(projectId);
//         } else {
//           const values = matchingSourceRows.map(r => r[sourceCol]).filter(v => v);
//           newValue = [...new Set(values)].join(', ');
//         }

//         if (forceRefresh || !targetRow[targetCol]) {
//           targetRow[targetCol] = newValue;
//         }

//         const cell = targetSheet.getRange(rowIndex + 2, targetCol + 1);
//         if (!newValue) {
//           cell.setBackground("#ffafcc");
//         } else {
//           cell.setBackground(null);
//         }
//       }
//     }

//     // Write back updated row
//     targetSheet.getRange(rowIndex + 2, 1, 1, targetRow.length).setValues([targetRow]);
//   });

//   // --- AFTER LOOP: send email if missing ---
//   Logger.log(`Total target rows processed: ${targetRows.length}`);
//   Logger.log(`Missing PO count: ${missingPoNos.length}`);

//   if (missingPoNos.length > 0) {
//     const recipient = " ";
//     const subject = "Unrecorded PO NOs detected in Target vs Source";
//     const body =
//       "The following PO NOs in the PO-PR MONITORING sheet are NOT recorded in the 2025 APP MONITORING sheet:\n\n" +
//       missingPoNos.map((p, i) => `${p}`).join("\n") +
//       "\n\nPlease update the APP Monitoring sheet accordingly.";

//     try {
//       MailApp.sendEmail(recipient, subject, body);
//       Logger.log('Notification email sent to: ' + recipient);
//     } catch (e) {
//       Logger.log('Failed to send email: ' + e.toString());
//     }
//   } else {
//     Logger.log('No missing PO NOs found — no email sent.');
//   }

//   SpreadsheetApp.flush();
// }

// // Wrappers
// function updateBlanksOnly() { updateTargetFromMonitoring(false); }
// function forceRefresh() { updateTargetFromMonitoring(true); }


// function appendPurchaseOrdersFromSource() {
//   // --- CONFIGURATION ---
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheetName = 'PO 2025';

//   const columnMapping = {
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'BID MONTH': 'PROJECT ID',       // Extract BID MONTH from PROJECT ID
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   // --- OPEN SHEETS ---
//   const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName(sourceSheetName);
//   const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(targetSheetName);

//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const existingTargetPOs = new Set(targetData.slice(1).map(r => r[targetHeader.indexOf('PO. NO.')]).filter(v => v));

//   // --- HELPERS ---
//   const getColIndex = (headerRow, colName) =>
//     headerRow.findIndex(h => h && h.toString().trim().toUpperCase() === colName.toUpperCase());

//   const extractBidMonth = (projectId) => {
//     if (!projectId) return '';
//     const idStr = projectId.toString().trim();
//     const dashMatch = idStr.match(/\((?:[A-Z]+-)?(\d{2})-/);
//     if (dashMatch) {
//       const monthNum = parseInt(dashMatch[1], 10);
//       return monthNum >= 1 && monthNum <= 12 ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' }) : '';
//     }
//     const compactMatch = idStr.match(/^(\d{2})(\d{2})-/);
//     if (compactMatch) {
//       const monthNum = parseInt(compactMatch[2], 10);
//       return monthNum >= 1 && monthNum <= 12 ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' }) : '';
//     }
//     return '';
//   };

//   // --- GET SOURCE COLUMN INDEXES ---
//   const sourcePoIndex = getColIndex(sourceHeader, 'PO NO.');
//   const sourceStatusIndex = getColIndex(sourceHeader, 'STATUS');

//   // --- FILTER UNIQUE POs ---
//   const poMap = new Map();
//   sourceRows.forEach(row => {
//     const status = row[sourceStatusIndex] ? row[sourceStatusIndex].toString().trim().toLowerCase() : '';
//     const poNoRaw = row[sourcePoIndex] ? row[sourcePoIndex].toString().trim() : '';
//     if (!poNoRaw || status !== 'purchase order' || existingTargetPOs.has(poNoRaw)) return;

//     if (!poMap.has(poNoRaw)) poMap.set(poNoRaw, row); // Keep only first occurrence
//   });

//   // --- PREPARE ROWS TO APPEND ---
//   const rowsToAppend = [];
//   poMap.forEach(sourceRow => {
//     const newRow = targetHeader.map(targetColName => {
//       const sourceColName = columnMapping[targetColName];
//       if (!sourceColName) return ''; // No mapping, leave blank

//       if (targetColName === 'BID MONTH') {
//         const projectId = sourceRow[getColIndex(sourceHeader, 'PROJECT ID')];
//         return extractBidMonth(projectId);
//       }

//       const sourceCol = getColIndex(sourceHeader, sourceColName);
//       return sourceCol !== -1 ? sourceRow[sourceCol] : '';
//     });
//     rowsToAppend.push(newRow);
//   });

//   Logger.log(`Appending ${rowsToAppend.length} unique PO(s) to target sheet '${targetSheetName}'`);
//   rowsToAppend.forEach(r => Logger.log(r));

//   if (rowsToAppend.length > 0) {
//     targetSheet
//       .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
//       .setValues(rowsToAppend);
//     Logger.log('Rows appended successfully.');
//   } else {
//     Logger.log('No new POs to append.');
//   }

//   SpreadsheetApp.flush();
// }

//2025 PR-PO Monitoring
// function updatePO2025_FromMonitoring() {
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheetName = 'PO 2025';

//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const targetSheet = ss.getSheetByName(targetSheetName);

//   const columnMapping = {
//     'DATE PREPARED':'DATE PREPARED (PO)',
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   const getColIndex = (header, name) =>
//     header.findIndex(h => h && h.toString().trim().toUpperCase() === name.toUpperCase());

//   /* ---------- LOAD SOURCE ---------- */
//   const sourceSheet = SpreadsheetApp
//     .openById(sourceSpreadsheetId)
//     .getSheetByName(sourceSheetName);

//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   const sourcePoCol = getColIndex(sourceHeader, 'PO NO.');
//   const sourceStatusCol = getColIndex(sourceHeader, 'STATUS');

//   /* ---------- LOAD TARGET ---------- */
//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const targetRows = targetData.slice(1);

//   const targetPoCol = getColIndex(targetHeader, 'PO. NO.');

//   /* ---------- BUILD TARGET PO SET ---------- */
//   const existingTargetPOs = new Set(
//     targetRows
//       .map(r => r[targetPoCol])
//       .filter(v => v)
//       .map(v => v.toString().trim().toUpperCase())
//   );

//   /* ---------- GROUP SOURCE BY PO ---------- */
//   const sourceByPO = new Map();

//   sourceRows.forEach(row => {
//     const status = row[sourceStatusCol]?.toString().trim();
//     const poRaw = row[sourcePoCol];
//     if (!poRaw || status !== 'Purchase Order') return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) sourceByPO.set(poKey, []);
//     sourceByPO.get(poKey).push(row);
//   });

//   /* ---------- APPEND NEW POs ---------- */
//   const rowsToAppend = [];
//   let appendCount = 0;

//   sourceByPO.forEach((rows, poKey) => {
//     if (existingTargetPOs.has(poKey)) return;

//     const newRow = Array(targetHeader.length).fill('');

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       if (targetColName === 'AMOUNT') {
//         newRow[tCol] = rows.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(rows.map(r => r[sCol]).filter(v => v))];
//         newRow[tCol] = values.join(', ');
//       }
//     }

//     rowsToAppend.push(newRow);
//     appendCount++;
//   });

//   if (rowsToAppend.length) {
//     targetSheet
//       .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
//       .setValues(rowsToAppend);
//   }

//   /* ---------- UPDATE EXISTING TARGET ROWS ---------- */
//   let updateCount = 0;

//   targetRows.forEach((targetRow, i) => {
//     const poRaw = targetRow[targetPoCol];
//     if (!poRaw) return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) return;

//     const sourceGroup = sourceByPO.get(poKey);
//     let updated = false;

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       let newValue = '';
//       if (targetColName === 'AMOUNT') {
//         newValue = sourceGroup.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(sourceGroup.map(r => r[sCol]).filter(v => v))];
//         newValue = values.join(', ');
//       }

//       if (targetRow[tCol] !== newValue) {
//         targetRow[tCol] = newValue;
//         updated = true;
//       }
//     }

//     if (updated) {
//       targetSheet
//         .getRange(i + 2, 1, 1, targetRow.length)
//         .setValues([targetRow]);
//       updateCount++;
//     }
//   });

//   /* ---------- LOGGING ---------- */
//   Logger.log(`Rows appended successfully: ${appendCount}`);
//   Logger.log(`Rows updated successfully: ${updateCount}`);

//   if (appendCount === 0) {
//     Logger.log('No new POs to append.');
//   }

//   SpreadsheetApp.flush();
// }

// function updatePO2025_FromMonitoring() {
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheetName = 'PO 2025';

//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const targetSheet = ss.getSheetByName(targetSheetName);

//   const columnMapping = {
//     'DATE PREPARED':'DATE PREPARED (PO)',
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   const getColIndex = (header, name) =>
//     header.findIndex(h => h && h.toString().trim().toUpperCase() === name.toUpperCase());

//   /* ---------- LOAD SOURCE ---------- */
//   const sourceSheet = SpreadsheetApp
//     .openById(sourceSpreadsheetId)
//     .getSheetByName(sourceSheetName);

//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   const sourcePoCol = getColIndex(sourceHeader, 'PO NO.');
//   const sourceStatusCol = getColIndex(sourceHeader, 'STATUS');

//   /* ---------- LOAD TARGET ---------- */
//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const targetRows = targetData.slice(1);

//   const targetPoCol = getColIndex(targetHeader, 'PO. NO.');

//   /* ---------- BUILD TARGET PO SET ---------- */
//   const existingTargetPOs = new Set(
//     targetRows
//       .map(r => r[targetPoCol])
//       .filter(v => v)
//       .map(v => v.toString().trim().toUpperCase())
//   );

//   /* ---------- GROUP SOURCE BY PO ---------- */
//   const sourceByPO = new Map();

//   sourceRows.forEach(row => {
//     const status = row[sourceStatusCol]?.toString().trim();
//     const poRaw = row[sourcePoCol];
//     if (!poRaw || status !== 'Purchase Order') return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) sourceByPO.set(poKey, []);
//     sourceByPO.get(poKey).push(row);
//   });

//   /* ---------- APPEND NEW POs ---------- */
//   const rowsToAppend = [];
//   let appendCount = 0;

//   sourceByPO.forEach((rows, poKey) => {
//     if (existingTargetPOs.has(poKey)) return;

//     const newRow = Array(targetHeader.length).fill('');

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       if (targetColName === 'AMOUNT') {
//         newRow[tCol] = rows.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(rows.map(r => r[sCol]).filter(v => v))];
//         newRow[tCol] = values.join(', ');
//       }
//     }

//     rowsToAppend.push(newRow);
//     appendCount++;
//   });

//   if (rowsToAppend.length) {
//     targetSheet
//       .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
//       .setValues(rowsToAppend);
//   }

//   /* ---------- UPDATE EXISTING TARGET ROWS ---------- */
//   let updateCount = 0;

//   targetRows.forEach((targetRow, i) => {
//     const poRaw = targetRow[targetPoCol];
//     if (!poRaw) return;

//     const poKey = poRaw.toString().trim().toUpperCase();
//     if (!sourceByPO.has(poKey)) return;

//     const sourceGroup = sourceByPO.get(poKey);
//     let updated = false;

//     for (const targetColName in columnMapping) {
//       const sourceColName = columnMapping[targetColName];
//       const tCol = getColIndex(targetHeader, targetColName);
//       const sCol = getColIndex(sourceHeader, sourceColName);
//       if (tCol === -1 || sCol === -1) continue;

//       let newValue = '';
//       if (targetColName === 'AMOUNT') {
//         newValue = sourceGroup.reduce(
//           (sum, r) => sum + (parseFloat(r[sCol]) || 0),
//           0
//         );
//       } else {
//         const values = [...new Set(sourceGroup.map(r => r[sCol]).filter(v => v))];
//         newValue = values.join(', ');
//       }

//       if (targetRow[tCol] !== newValue) {
//         targetRow[tCol] = newValue;
//         updated = true;
//       }
//     }

//     if (updated) {
//       targetSheet
//         .getRange(i + 2, 1, 1, targetRow.length)
//         .setValues([targetRow]);
//       updateCount++;
//     }
//   });

//   /* ---------- LOGGING ---------- */
//   Logger.log(`Rows appended successfully: ${appendCount}`);
//   Logger.log(`Rows updated successfully: ${updateCount}`);

//   if (appendCount === 0) {
//     Logger.log('No new POs to append.');
//   }

//   SpreadsheetApp.flush();
// }

// function updateTargetFromMonitoring(forceRefresh = false) {
//   // --- CONFIGURATION ---
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

//   // --- MAPPED COLUMNS ---
//   const columnMapping = {
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'BID MONTH': 'POSTING DATE',
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   const manualColumns = ['DATE PREPARED MM-DD', 'RECEIVED BY', 'DATE RECEIVED MM-DD', 
//                          'RECEIVED BY2', 'DATE RECEIVED3 MM-DD', 'DATE RETRIEVED MM-DD',
//                          'REMARKS', 'COA TRANSMITTAL', 'SCAN COPY', 'NAS'];

//   // --- OPEN SOURCE SHEET ---
//   const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName(sourceSheetName);
//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   // --- OPEN TARGET SHEET ---
//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const targetRows = targetData.slice(1);

//   // --- HELPERS ---
//   const getColIndex = (headerRow, colName) => 
//     headerRow.findIndex(h => h && h.toString().trim().toUpperCase() === colName.toUpperCase());

//   // --- Helper: Extract BID MONTH from PROJECT ID ---
//   const extractBidMonth = (projectId) => {
//     if (!projectId) return '';
//     const idStr = projectId.toString().trim();

//     const dashMatch = idStr.match(/\((?:[A-Z]+-)?(\d{2})-/);
//     if (dashMatch) {
//       const monthNum = parseInt(dashMatch[1], 10);
//       return monthNum >= 1 && monthNum <= 12
//         ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' })
//         : '';
//     }

//     const compactMatch = idStr.match(/^(\d{2})(\d{2})-/);
//     if (compactMatch) {
//       const monthNum = parseInt(compactMatch[2], 10);
//       return monthNum >= 1 && monthNum <= 12
//         ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' })
//         : '';
//     }

//     return '';
//   };

//   // --- Map target PO No. column ---
//   const targetPoCol = getColIndex(targetHeader, 'PO. NO.');
//   const sourcePoIndex = getColIndex(sourceHeader, 'PO NO.');

//   // --- Collect missing PO NOs ---
//   const missingPoNos = [];
//   const missingPoSet = new Set();
//   const missingRows = [];

//   // --- MAIN LOOP ---
//   targetRows.forEach((targetRow, rowIndex) => {
//     const poNoRaw = targetRow[targetPoCol];
//     const poKey = (poNoRaw == null) ? '' : poNoRaw.toString().trim();
//     if (!poKey) return;

//     const matchingSourceRows = sourceRows.filter(srcRow => {
//       const v = srcRow[sourcePoIndex];
//       return v != null && v.toString().trim() === poKey;
//     });

//     const poCell = targetSheet.getRange(rowIndex + 2, targetPoCol + 1);

//     if (matchingSourceRows.length === 0) {
//       // --- Highlight PO NO if not found in source ---
//       poCell.setBackground("#ffafcc");

//       // Track missing POs
//       if (!missingPoSet.has(poKey)) {
//         missingPoSet.add(poKey);
//         missingPoNos.push(poKey);
//         missingRows.push(rowIndex + 2); // 1-indexed row
//         Logger.log(`Missing PO NO detected: ${poKey} (row ${rowIndex + 2})`);
//       }
//     } else {
//       poCell.setBackground(null);

//       // --- Process mapped columns only if PO NO exists ---
//       for (let targetColName in columnMapping) {
//         const sourceColName = columnMapping[targetColName];
//         const targetCol = getColIndex(targetHeader, targetColName);
//         const sourceCol = getColIndex(sourceHeader, sourceColName);
//         if (targetCol === -1 || sourceCol === -1) continue;

//         let newValue = '';
//         if (targetColName === 'AMOUNT') {
//           newValue = matchingSourceRows.reduce((sum, r) => sum + (parseFloat(r[sourceCol]) || 0), 0);
//         } else if (targetColName === 'BID MONTH') {
//           const projectId = matchingSourceRows[0][getColIndex(sourceHeader, 'PROJECT ID')];
//           newValue = extractBidMonth(projectId);
//         } else {
//           const values = matchingSourceRows.map(r => r[sourceCol]).filter(v => v);
//           newValue = [...new Set(values)].join(', ');
//         }

//         if (forceRefresh || !targetRow[targetCol]) {
//           targetRow[targetCol] = newValue;
//         }

//         const cell = targetSheet.getRange(rowIndex + 2, targetCol + 1);
//         if (!newValue) {
//           cell.setBackground("#ffafcc");
//         } else {
//           cell.setBackground(null);
//         }
//       }
//     }

//     // Write back updated row
//     targetSheet.getRange(rowIndex + 2, 1, 1, targetRow.length).setValues([targetRow]);
//   });

//   // --- AFTER LOOP: send email if missing ---
//   Logger.log(`Total target rows processed: ${targetRows.length}`);
//   Logger.log(`Missing PO count: ${missingPoNos.length}`);

//   if (missingPoNos.length > 0) {
//     const recipient = " ";
//     const subject = "Unrecorded PO NOs detected in Target vs Source";
//     const body =
//       "The following PO NOs in the PO-PR MONITORING sheet are NOT recorded in the 2025 APP MONITORING sheet:\n\n" +
//       missingPoNos.map((p, i) => `${p}`).join("\n") +
//       "\n\nPlease update the APP Monitoring sheet accordingly.";

//     try {
//       MailApp.sendEmail(recipient, subject, body);
//       Logger.log('Notification email sent to: ' + recipient);
//     } catch (e) {
//       Logger.log('Failed to send email: ' + e.toString());
//     }
//   } else {
//     Logger.log('No missing PO NOs found — no email sent.');
//   }

//   SpreadsheetApp.flush();
// }

// // Wrappers
// function updateBlanksOnly() { updateTargetFromMonitoring(false); }
// function forceRefresh() { updateTargetFromMonitoring(true); }


// function appendPurchaseOrdersFromSource() {
//   // --- CONFIGURATION ---
//   const sourceSpreadsheetId = '1ALfrVsk1YuaGntqP82uqkSqMSvPpX03tX9OUxrTFYXI';
//   const sourceSheetName = '2025 APP Monitoring';
//   const targetSheetName = 'PO 2025';

//   const columnMapping = {
//     'CAF NUMBER': 'CAF NO.',
//     'PO. NO.': 'PO NO.',
//     'DESCRIPTION/ PARTICULARS': 'PROJECT TITLE',
//     'AMOUNT': 'PO TOTAL COST',
//     'PR NO.': 'PR NO.',
//     'AREA': 'END-USER',
//     'SUPPLIER': 'SUPPLIER',
//     'METHOD': 'PROCUREMENT METHOD PO',
//     'BID NO': 'PROJECT ID',
//     'PHILGEPS NO.': 'PHILGEPS REFERENCE NO.',
//     'BID MONTH': 'PROJECT ID',       // Extract BID MONTH from PROJECT ID
//     'FUND SOURCE': 'SOURCE OF FUNDS'
//   };

//   // --- OPEN SHEETS ---
//   const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName(sourceSheetName);
//   const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(targetSheetName);

//   const sourceData = sourceSheet.getDataRange().getValues();
//   const sourceHeader = sourceData[0];
//   const sourceRows = sourceData.slice(1);

//   const targetData = targetSheet.getDataRange().getValues();
//   const targetHeader = targetData[0];
//   const existingTargetPOs = new Set(targetData.slice(1).map(r => r[targetHeader.indexOf('PO. NO.')]).filter(v => v));

//   // --- HELPERS ---
//   const getColIndex = (headerRow, colName) =>
//     headerRow.findIndex(h => h && h.toString().trim().toUpperCase() === colName.toUpperCase());

//   const extractBidMonth = (projectId) => {
//     if (!projectId) return '';
//     const idStr = projectId.toString().trim();
//     const dashMatch = idStr.match(/\((?:[A-Z]+-)?(\d{2})-/);
//     if (dashMatch) {
//       const monthNum = parseInt(dashMatch[1], 10);
//       return monthNum >= 1 && monthNum <= 12 ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' }) : '';
//     }
//     const compactMatch = idStr.match(/^(\d{2})(\d{2})-/);
//     if (compactMatch) {
//       const monthNum = parseInt(compactMatch[2], 10);
//       return monthNum >= 1 && monthNum <= 12 ? new Date(2000, monthNum - 1).toLocaleString('default', { month: 'long' }) : '';
//     }
//     return '';
//   };

//   // --- GET SOURCE COLUMN INDEXES ---
//   const sourcePoIndex = getColIndex(sourceHeader, 'PO NO.');
//   const sourceStatusIndex = getColIndex(sourceHeader, 'STATUS');

//   // --- FILTER UNIQUE POs ---
//   const poMap = new Map();
//   sourceRows.forEach(row => {
//     const status = row[sourceStatusIndex] ? row[sourceStatusIndex].toString().trim().toLowerCase() : '';
//     const poNoRaw = row[sourcePoIndex] ? row[sourcePoIndex].toString().trim() : '';
//     if (!poNoRaw || status !== 'purchase order' || existingTargetPOs.has(poNoRaw)) return;

//     if (!poMap.has(poNoRaw)) poMap.set(poNoRaw, row); // Keep only first occurrence
//   });

//   // --- PREPARE ROWS TO APPEND ---
//   const rowsToAppend = [];
//   poMap.forEach(sourceRow => {
//     const newRow = targetHeader.map(targetColName => {
//       const sourceColName = columnMapping[targetColName];
//       if (!sourceColName) return ''; // No mapping, leave blank

//       if (targetColName === 'BID MONTH') {
//         const projectId = sourceRow[getColIndex(sourceHeader, 'PROJECT ID')];
//         return extractBidMonth(projectId);
//       }

//       const sourceCol = getColIndex(sourceHeader, sourceColName);
//       return sourceCol !== -1 ? sourceRow[sourceCol] : '';
//     });
//     rowsToAppend.push(newRow);
//   });

//   Logger.log(`Appending ${rowsToAppend.length} unique PO(s) to target sheet '${targetSheetName}'`);
//   rowsToAppend.forEach(r => Logger.log(r));

//   if (rowsToAppend.length > 0) {
//     targetSheet
//       .getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, targetHeader.length)
//       .setValues(rowsToAppend);
//     Logger.log('Rows appended successfully.');
//   } else {
//     Logger.log('No new POs to append.');
//   }

//   SpreadsheetApp.flush();
// }
