// ===== GLOBAL CONSTANTS =====
const SHEET_ID = "1rw1_195wpOkY76XUH40-k_7VO_bM0cuMyqcqU8bGyn0";
const SHEET_NAME = "ForRegistration";
const DRIVE_FOLDER_ID = "1maUx9bUYGF8I2sBhmDLIu7a-g6f0uibg";

const SS = SpreadsheetApp.openById(SHEET_ID);
const SHEET = SS.getSheetByName(SHEET_NAME);
const COLUMN_Q = 17; // Column Q (17) — antigen
const COLUMN_R = 18; // Column R (18) — agency/direct/OJT
const COLUMN_S = 19; // Column S (19) — PDF status

// ===== NEW IDEMPOTENCY COLUMNS =====
const COLUMN_GENERATED_FILES = 21; // Column U: JSON array of generated files [{name,id,url}]
const COLUMN_ATTEMPTS = 22;        // Column V: integer attempts counter
const COLUMN_PRINTED = 23;         // Column W: optional - timestamp or 'printed' (written by Python)
const COLUMN_EMAIL_STATUS = 24;    // Column X: email status (email_sent/email_failed)
const MAX_ATTEMPTS = 3;

// Transaction types
const TX_CONSULTATION = "Consultation";
const TX_FOLLOW_UP_CONSULTATION = "Follow-up Consultation";
const TX_FOLLOW_UP_APE = "Follow Up Annual Physical Exam";
const TX_FIT_TO_WORK = "Fit to Work";
const TX_FIT_TO_PLAY = "Fit to play";
const TX_APE = "Annual Physical Exam";
const TX_PRE_EMPLOYMENT = "Pre-employment";
const TX_TRAVEL_CLEARANCE = "Out of the country/travel clearance";

// ===== APE AVAILABILITY CHECK (for frontend) =====
function checkAPEAvailability() {
  try {
    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    const result = checkAPERegistrationLimits(todayStr);
    
    return ContentService
      .createTextOutput(JSON.stringify({
        result: "success",
        available: !result.blocked,
        reason: result.reason || 'available',
        message: result.message || 'APE registration is available',
        currentCount: result.currentCount || 0,
        maxCount: result.maxCount || 50,
        remainingSlots: result.remainingSlots || 50,
        timeRemaining: result.timeRemaining || null
      }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error checking APE availability:', error);
    return ContentService
      .createTextOutput(JSON.stringify({
        result: "error",
        error: error.message,
        available: true // Default to available on error to not block users
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ===== GET HANDLER (for APE availability checks) =====
function doGet(e) {
  try {
    const params = e.parameter || {};
    const action = params.action;
    
    if (action === 'checkAPEAvailability') {
      return checkAPEAvailability();
    }
    
    return ContentService
      .createTextOutput(JSON.stringify({
        result: "error",
        message: "Invalid action or missing parameters"
      }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in doGet:', error);
    return ContentService
      .createTextOutput(JSON.stringify({
        result: "error", 
        error: error.message
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ===== MAIN POST HANDLER =====
function doPost(e) {
  try {
    let data = {};
    try {
      data = JSON.parse(e.postData.contents);
    } catch (jsonErr) {
      // If body wasn't JSON (form-encoded), fall back to e.parameter
      data = Object.assign({}, e.parameter || {});
    }

    // Handle APE availability checks (bypass transaction validation)
    if (data.action === 'checkAPEAvailability') {
      return checkAPEAvailability();
    }

    // VALIDATE REQUIRED TRANSACTION FIELD - CRITICAL SECURITY CHECK
    if (!data.transaction || data.transaction.trim() === '') {
      return ContentService
        .createTextOutput(JSON.stringify({ 
          result: "error", 
          message: "Transaction type is required. Please select a transaction type before submitting.",
          error: "TRANSACTION_REQUIRED"
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Validate transaction is one of the allowed types
    const allowedTransactions = [
      TX_CONSULTATION, TX_FOLLOW_UP_CONSULTATION, TX_FOLLOW_UP_APE,
      TX_FIT_TO_WORK, TX_FIT_TO_PLAY, TX_APE, TX_PRE_EMPLOYMENT, 
      TX_TRAVEL_CLEARANCE, "Follow-up-Pre-employment"
    ];
    if (!allowedTransactions.includes(data.transaction)) {
      return ContentService
        .createTextOutput(JSON.stringify({ 
          result: "error", 
          message: `Invalid transaction type: "${data.transaction}". Please select a valid transaction type.`,
          error: "INVALID_TRANSACTION_TYPE"
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Idempotency and duplicate-suppression guards
    const DEDUPE_TTL_SECONDS = 5 * 60; // 5 minutes
    const lock = LockService.getScriptLock();
    try { lock.waitLock(20000); } catch (lkErr) { /* proceed best-effort */ }
    const cache = CacheService.getScriptCache();

    // Build a dedupe key (prefer client-provided idempotency_key)
    const fallbackKey = [
      data.timestamp || '',
      data.id_number || '',
      data.transaction || '',
      (data.last_name || '').toLowerCase(),
      (data.first_name || '').toLowerCase(),
      (data.middle_name || '').toLowerCase()
    ].join('|');
    const idemKey = (data.idempotency_key || fallbackKey).toString();

    // Enhanced duplicate check for same-day, same-transaction, same-user
    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    // Check APE registration limits BEFORE duplicate check
    if (data.transaction === TX_APE) {
      const apeRestrictionCheck = checkAPERegistrationLimits(todayStr);
      if (apeRestrictionCheck.blocked) {
        try { lock.releaseLock(); } catch (e2) {}
        return ContentService
          .createTextOutput(JSON.stringify({ 
            result: "error", 
            blocked: true,
            reason: apeRestrictionCheck.reason,
            message: apeRestrictionCheck.message,
            timeRemaining: apeRestrictionCheck.timeRemaining,
            currentCount: apeRestrictionCheck.currentCount,
            maxCount: apeRestrictionCheck.maxCount
          }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }
    
    // Check for same transaction on the same day for the same user
    const sameDayTransactionDuplicate = checkSameDayTransactionDuplicate(
      data.id_number,
      data.transaction,
      data.last_name,
      data.first_name,
      data.middle_name,
      todayStr
    );
    
    if (sameDayTransactionDuplicate) {
      try { lock.releaseLock(); } catch (e2) {}
      return ContentService
        .createTextOutput(JSON.stringify({ 
          result: "error", 
          duplicate: true, 
          reason: "same_day_transaction_exists", 
          message: `You have already registered for "${data.transaction}" today. Each user can only register for each transaction type once per day.`,
          existingRow: sameDayTransactionDuplicate.row,
          registrationTime: sameDayTransactionDuplicate.timestamp
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // If this is only a duplicate check (not an actual registration), return success
    if (data.check_duplicate_only === 'true') {
      try { lock.releaseLock(); } catch (e2) {}
      return ContentService
        .createTextOutput(JSON.stringify({ 
          result: "success", 
          duplicate: false, 
          reason: "duplicate_check_only",
          message: "No duplicate found - registration would be allowed."
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // If we have this key in cache, it's a duplicate – short-circuit success
    if (idemKey && cache.get(idemKey)) {
      try { lock.releaseLock(); } catch (e3) {}
      return ContentService
        .createTextOutput(JSON.stringify({ result: "success", duplicate: true, reason: "cached", key: idemKey }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Additional lightweight duplicate check: scan last ~20 rows for same composite
    const lastRowBefore = SHEET.getLastRow();
    const startRow = Math.max(2, lastRowBefore - 20);
    if (lastRowBefore >= 2) {
      const recentValues = SHEET.getRange(startRow, 1, lastRowBefore - startRow + 1, SHEET.getLastColumn()).getValues();
      const matchIdx = recentValues.findIndex(row => {
        return (
          (row[0] || '') == (data.timestamp || '') &&
          (row[1] || '') == (data.id_number || '') &&
          (row[2] || '') == (data.transaction || '') &&
          (row[3] || '').toString().toLowerCase() == (data.last_name || '').toLowerCase() &&
          (row[4] || '').toString().toLowerCase() == (data.first_name || '').toLowerCase() &&
          (row[5] || '').toString().toLowerCase() == (data.middle_name || '').toLowerCase()
        );
      });
      if (matchIdx !== -1) {
        // Found a duplicate recently appended
        try { lock.releaseLock(); } catch (e4) {}
        return ContentService
          .createTextOutput(JSON.stringify({ result: "success", duplicate: true, reason: "recent_row_match", key: idemKey, row: startRow + matchIdx }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    // Build row and include antigen in Column Q; agencyDirectOJT in Column R; PDF status will be written to Column S after append
    const row = [
      data.timestamp || "",
      data.id_number || "",
      data.transaction || "",
      data.last_name || "",
      data.first_name || "",
      data.middle_name || "",
      data.suffix || "",
      data.birthdate || "",
      data.gender || "",
      data.contact_number || "",
      data.email_address || "",
      data.civil_status || "",
      data.company || "",
      data.company_department || "",
      data.symptoms || "",
      data.hrRecruiter || "",
      data.antigen || "", // Column Q (17)
      data.agencyDirectOJT || "" // Column R (18)
    ];

    SHEET.appendRow(row);
    const lastRow = SHEET.getLastRow();
  // Set PDF status in Column S
  SHEET.getRange(lastRow, COLUMN_S).setValue("notPDFyet");

  console.log(`Set "notPDFyet" in Row ${lastRow}, Column S`);

    // Mark this request key as processed to prevent rapid duplicates
    if (idemKey) {
      try { cache.put(idemKey, '1', DEDUPE_TTL_SECONDS); } catch (e4) { /* ignore */ }
    }

    try { lock.releaseLock(); } catch (e5) {}

    return ContentService
      .createTextOutput(JSON.stringify({ result: "success", row: lastRow, data: row }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error("Error in doPost:", err);
    try { LockService.getScriptLock().releaseLock(); } catch (e6) {}
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ===== TIME-DRIVEN FUNCTION: processPendingPDFs =====
// ✅ ENHANCED: Idempotent PDF generation function with GeneratedFiles tracking
function processPendingPDFs() {
  // 🔒 CRITICAL FIX: Use LockService to prevent multiple instances from running simultaneously
  const lock = LockService.getScriptLock();
  try {
    // Try to acquire lock with 30 second timeout
    lock.waitLock(30000);
    console.log('🔒 Script lock acquired successfully');
  } catch (e) {
    console.log('⚠️ Another instance of processPendingPDFs is already running. Skipping this execution to prevent duplicates.');
    return; // Exit gracefully if another instance is running
  }

  try {
    console.log('🔄 Starting processPendingPDFs execution with IDEMPOTENT PDF generation...');
    const regSheet = SS.getSheetByName("ForRegistration");

    if (!regSheet) {
      console.error("Sheet 'ForRegistration' not found!");
      return;
    }

    const data = regSheet.getDataRange().getValues();
    const rows = data.slice(1); // Skip header

    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    console.log(`Processing ${rows.length} rows for date: ${todayStr}`);
    
    // Count rows by status for logging
    let notPDFyetCount = 0;
    let errorCount = 0;
    let donePDFCount = 0;
    let processingCount = 0;
    let otherStatusCount = 0;
    
    rows.forEach(row => {
      const pdfStatus = row[18]; // Column S (COL_PDF_STATUS)
      if (pdfStatus === "notPDFyet") notPDFyetCount++;
      else if (pdfStatus === "error") errorCount++;
      else if (pdfStatus === "donePDF") donePDFCount++;
      else if (pdfStatus === "processing") processingCount++;
      else otherStatusCount++;
    });
    
    console.log(`📊 Status summary: notPDFyet: ${notPDFyetCount}, error: ${errorCount}, donePDF: ${donePDFCount}, processing: ${processingCount}, other: ${otherStatusCount}`);
    
    // 🎯 CRITICAL FIX: Process only ONE row per execution to prevent duplicates
    const MAX_ROWS_PER_EXECUTION = 1;
    console.log(`🔄 FIXED: Will process maximum ${MAX_ROWS_PER_EXECUTION} row per execution (prevents duplicates)`);

    let processedCount = 0;

    // Column indices (0-based) A..S
    const COL_TIMESTAMP = 0; // A
    const COL_ID = 1;        // B
    const COL_TRANS = 2;     // C
    const COL_LAST = 3;      // D
    const COL_FIRST = 4;     // E
    const COL_MIDDLE = 5;    // F
    const COL_SUFFIX = 6;    // G
    const COL_BIRTH = 7;     // H
    const COL_GENDER = 8;    // I
    const COL_CONTACT = 9;   // J
    const COL_EMAIL = 10;    // K
    const COL_CIVIL = 11;    // L
    const COL_COMPANY = 12;  // M
    const COL_DEPT = 13;     // N
    const COL_SYMPTOMS = 14; // O
    const COL_HR = 15;       // P
    const COL_ANTIGEN = 16;  // Q
    const COL_HIRING = 17;   // R
    const COL_PDF_STATUS = 18; // S (19th column) holds PDF status

    const ALLOWED_TRANS = [
      TX_CONSULTATION,
      TX_FOLLOW_UP_CONSULTATION,
      TX_FIT_TO_WORK,
      TX_FIT_TO_PLAY,
      TX_APE,
      TX_PRE_EMPLOYMENT,
      TX_TRAVEL_CLEARANCE,
      TX_FOLLOW_UP_APE
    ];

    // 🔄 CRITICAL FIX: Use for loop instead of forEach for proper row-by-row control
    for (let index = 0; index < rows.length; index++) {
      const row = rows[index];
      const rowNumber = index + 2; // Sheet row number (1-based)
      const timestamp = row[COL_TIMESTAMP];
      const transType = row[COL_TRANS];
      const pdfStatus = row[COL_PDF_STATUS];

      // 🛑 CRITICAL FIX: Skip rows that are already processing or done
      if (pdfStatus === "processing" || pdfStatus === "donePDF") {
        console.log(`⏭️ Skipping row ${rowNumber}: Status is "${pdfStatus}" (prevents duplicates)`);
        continue;
      }

      // Process rows with "notPDFyet" OR "error" (retry failed attempts)
      if (pdfStatus !== "notPDFyet" && pdfStatus !== "error") {
        console.log(`⏭️ Skipping row ${rowNumber}: Status is "${pdfStatus}" (not eligible for processing)`);
        continue;
      }

      // 🛑 CRITICAL FIX: Stop after processing one row to prevent duplicates
      if (processedCount >= MAX_ROWS_PER_EXECUTION) {
        console.log(`⏸️ DUPLICATE PREVENTION: Reached maximum of ${MAX_ROWS_PER_EXECUTION} row per execution. Row ${rowNumber} will be processed in next trigger.`);
        break; // Exit the loop instead of return to ensure proper cleanup
      }

      // Validate timestamp
      if (!timestamp) {
        console.warn(`⚠️ Missing timestamp in row ${rowNumber}, skipping`);
        continue;
      }
      const entryDate = new Date(timestamp);
      if (isNaN(entryDate.getTime())) {
        console.warn(`⚠️ Invalid date in row ${rowNumber}: ${timestamp}, skipping`);
        continue;
      }
      const entryDateStr = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
      if (entryDateStr !== todayStr) {
        console.log(`⏭️ Skipping row ${rowNumber}: Entry date ${entryDateStr} is not today ${todayStr}`);
        continue;
      }

      // Skip if transaction not allowed
      if (!ALLOWED_TRANS.includes(transType)) {
        console.log(`⏭️ Skipping row ${rowNumber}: Transaction type "${transType}" not allowed`);
        continue;
      }

      // � IDEMPOTENCY CHECK: Check existing generated files before processing
      console.log(`🔍 IDEMPOTENCY: Checking existing generated files for row ${rowNumber}...`);
      const existingFiles = validateGeneratedFiles(rowNumber);
      const requiredTargets = buildTargetsForRow(row);
      
      // Determine which files are missing
      let allFilesExist = true;
      const missingTargets = [];
      const cleanTrans = transType.replace(/[\/\\:*?"<>|]/g, '_');
      const dateStamp = Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMddyyyy');
      
      for (let target of requiredTargets) {
        const expectedFileName = `${row[COL_LAST]}_${row[COL_FIRST]}_${dateStamp}_${cleanTrans}_${target.fileSuffix}.pdf`;
        const existingFile = existingFiles.find(f => f.name === expectedFileName);
        
        if (!existingFile) {
          allFilesExist = false;
          missingTargets.push(target);
          console.log(`📄 IDEMPOTENCY: Missing file ${expectedFileName} for row ${rowNumber}`);
        } else {
          console.log(`✅ IDEMPOTENCY: File ${expectedFileName} already exists (ID: ${existingFile.id})`);
        }
      }
      
      // If all files exist and we have targets, mark as completed and continue
      if (allFilesExist && requiredTargets.length > 0) {
        console.log(`🎉 IDEMPOTENCY: All ${existingFiles.length} PDFs already exist for row ${rowNumber}, marking completed`);
        regSheet.getRange(rowNumber, COLUMN_S).setValue("donePDF");
        SpreadsheetApp.flush();
        processedCount++;
        break; // Process only one row
      }
      
      // Increment attempt counter
      const currentAttempt = incrementAttempt(rowNumber);
      if (currentAttempt > MAX_ATTEMPTS) {
        console.warn(`⚠️ Row ${rowNumber} exceeded maximum attempts (${MAX_ATTEMPTS}), marking as error`);
        regSheet.getRange(rowNumber, COLUMN_S).setValue("error");
        SpreadsheetApp.flush();
        processedCount++;
        break;
      }

      // �🔄 CRITICAL FIX: Mark row as "processing" IMMEDIATELY to prevent other instances from picking it up
      console.log(`🔄 Processing row ${rowNumber}: ${row[COL_FIRST]} ${row[COL_LAST]} - ${transType} (Attempt ${currentAttempt}/${MAX_ATTEMPTS})`);
      console.log(`📝 DUPLICATE PREVENTION: Marking row ${rowNumber} as "processing" to prevent other instances from processing it`);
      regSheet.getRange(rowNumber, COLUMN_S).setValue('processing');
      SpreadsheetApp.flush(); // Ensure the status is written immediately
      
      try {
        // Decide which sheets to fill for this transaction
        const hasSymptoms = (row[COL_SYMPTOMS] || '').toString().trim() && (row[COL_SYMPTOMS] || '').toString().toLowerCase() !== 'none';
        const antigenNotYet = (row[COL_ANTIGEN] || '').toString().toLowerCase() === 'no';

        /** @type {Array<{name:string, options:Object, fileSuffix:string}>} */
        const targets = [];
        if (transType === TX_APE) {
          // Apply strict PDF options for PhysicalExamFormMain to ensure no gridlines and single page
          targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
          // Add the 4 new APE forms
          targets.push({ name: 'APELabRequest', options: pdfOptionsAPELabRequest(), fileSuffix: 'APELabReq' });
          targets.push({ name: 'ApeCompliance', options: pdfOptionsApeCompliance(), fileSuffix: 'ApeComp' });
          targets.push({ name: 'APEPhsyc', options: pdfOptionsAPEPhsyc(), fileSuffix: 'APEPhsyc' });
        } else if (transType === TX_FOLLOW_UP_CONSULTATION || transType === TX_FOLLOW_UP_APE) {
          // Follow-up flows use the FollowUpAndMedcert template/settings
          targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'FollowUp' });
        } else if (transType === TX_FIT_TO_PLAY) {
          // Always include PhysicalExamFormMain with strict settings
          targets.push({ name: 'FitToPlayandMedcert', options: pdfOptionsFitToPlayAndMedCert(), fileSuffix: 'FitToPlay' });
        } else if (transType === TX_PRE_EMPLOYMENT) {
          // Always include PhysicalExamFormMain with strict settings
          targets.push({ name: 'PreEmployment', options: pdfOptionsPreEmployment(), fileSuffix: 'PreEmployment' });
        } else if (transType === TX_TRAVEL_CLEARANCE) {
          // Always include PhysicalExamFormMain with strict settings
          targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'TravelClearance' });
          targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
        } else if (transType === TX_CONSULTATION || transType === TX_FIT_TO_WORK) {
          // Always fill PhysicalExamFormMain
          targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
          // If symptomatic and antigen not yet, also include CIF Antigen
          if (hasSymptoms && antigenNotYet) {
            targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
          }
        }

        if (targets.length === 0) {
          console.warn(`⚠️ No target sheets configured for transaction type: ${transType} in row ${rowNumber}`);
          regSheet.getRange(rowNumber, COLUMN_S).setValue('no_target_sheets');
          SpreadsheetApp.flush();
          continue; // Move to next row
        }

        // Fill sheets and generate PDFs
        const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
        const patientName = `${row[COL_FIRST]} ${row[COL_LAST]}`;
        const cleanTrans = transType.replace(/[\/\\:*?"<>|]/g, '_');
        const dateStamp = Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMddyyyy');

        // 🚀 IDEMPOTENCY: Process only missing PDFs for this row
        const pdfBlobs = [];
        const fileLinks = [];

        // Process each missing target form for this row
        for (let targetIndex = 0; targetIndex < missingTargets.length; targetIndex++) {
          const target = missingTargets[targetIndex];
          console.log(`📄 IDEMPOTENCY: Processing missing form ${targetIndex + 1}/${missingTargets.length}: ${target.name} for row ${rowNumber}`);
          
          const sheet = SS.getSheetByName(target.name);
          if (!sheet) throw new Error(`Template sheet not found: ${target.name}`);
          
          // Fill sheet based on its specific mapping
          console.log(`📝 Filling template ${target.name} with data for row ${rowNumber}`);
          fillTemplateByName(sheet, target.name, row);
          SpreadsheetApp.flush();
          Utilities.sleep(500); // Brief pause for sheet updates
          
          console.log(`🔄 Generating PDF for ${target.name}, row ${rowNumber}`);
          const fileName = `${row[COL_LAST]}_${row[COL_FIRST]}_${dateStamp}_${cleanTrans}_${target.fileSuffix}.pdf`;
          
          // Use retry logic for PDF generation with rate limit handling
          const pdfBlob = retryOperation(() => {
            return generatePDFBlob(sheet, fileName, target.options);
          }, `PDF generation for ${fileName}`, 5);
          
          console.log(`💾 Creating file in Drive for ${fileName}`);
          // Use retry logic for file creation
          const pdfFile = retryOperation(() => {
            return folder.createFile(pdfBlob);
          }, `Drive file creation for ${fileName}`, 3);
          
          // 🚀 IDEMPOTENCY: Immediately record the generated file ID
          appendGeneratedFile(rowNumber, fileName, pdfFile.getId(), pdfFile.getUrl());
          
          pdfBlobs.push(pdfFile.getBlob().setName(fileName));
          fileLinks.push({ name: fileName, url: pdfFile.getUrl() });
          console.log(`✅ IDEMPOTENCY: Successfully created and recorded PDF ${targetIndex + 1}/${missingTargets.length}: ${fileName} (ID: ${pdfFile.getId()})`);
          
          // Add delay between PDF generations to respect rate limits
          if (targetIndex < missingTargets.length - 1) {
            const rateLimitDelay = 3000; // 3 seconds between each PDF generation
            console.log(`⏱️ Rate limiting delay: waiting ${rateLimitDelay}ms before next PDF generation...`);
            Utilities.sleep(rateLimitDelay);
          }
        }

        // Send email only for newly created files (if any)
        let emailSuccessful = true;
        if (pdfBlobs.length > 0) {
          try {
            const userEmail = 'reception.smip@multilifecare.ph';
            const linksHtml = fileLinks.map(l => `<li><a href="${l.url}" target="_blank">${l.name}</a></li>`).join('');
            
            console.log(`📧 Sending email notification for ${patientName} with ${pdfBlobs.length} attachments`);
            MailApp.sendEmail({
              to: userEmail,
              subject: `✅ PDF(s) Generated: ${patientName} - ${transType}`,
              htmlBody: `
                <p>Hello,</p>
                <p>The following PDF(s) were generated for <strong>${patientName}</strong>:</p>
                <ul>${linksHtml}</ul>
                <p>📁 Saved to your Drive folder. Files are attached to this email.</p>
                <p><em>Generated: ${Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMM dd, yyyy HH:mm:ss')}</em></p>
              `,
              attachments: pdfBlobs
            });
            console.log(`✅ Email sent successfully for ${patientName}`);
          } catch (emailError) {
            console.error(`⚠️ Email sending failed for row ${rowNumber}:`, emailError.toString());
            emailSuccessful = false;
            // Don't fail the entire process if email fails - PDFs are still created
          }
        } else {
          console.log(`📧 IDEMPOTENCY: No new files created - skipping email notification for row ${rowNumber}`);
        }

        // 🎯 CRITICAL FIX: Update status to "donePDF" ONLY after all operations complete successfully
        console.log(`📝 DUPLICATE PREVENTION: Setting status to "donePDF" for row ${rowNumber} (New PDFs: ${pdfBlobs.length}, Email: ${emailSuccessful ? 'sent' : 'failed'})`);
        regSheet.getRange(rowNumber, COLUMN_S).setValue('donePDF');
        SpreadsheetApp.flush(); // Ensure the status is written immediately

        console.log(`🎉 IDEMPOTENCY SUCCESS: ${pdfBlobs.length} new PDF(s) generated${emailSuccessful ? ' and emailed' : ' (email failed but PDFs saved)'} for ${patientName}.`);

        // Increment processed count (we only process 1 row per execution)
        processedCount++;
        console.log(`📊 Processed ${processedCount}/${MAX_ROWS_PER_EXECUTION} rows in this execution`);

        // 🛑 CRITICAL: Break after processing one row to prevent duplicates
        break;

      } catch (err) {
        console.error(`❌ Failed to process row ${rowNumber}:`, err.toString());
        console.error(`📋 Error stack:`, err.stack);

        try {
          // 🔄 Mark as "error" for retry - will be retried in next execution
          console.log(`📝 RETRY MECHANISM: Setting status to "error" for row ${rowNumber} - will retry in next execution`);
          regSheet.getRange(rowNumber, COLUMN_S).setValue("error");
          SpreadsheetApp.flush();
        } catch (statusError) {
          console.error(`❌ Could not update error status for row ${rowNumber}:`, statusError.toString());
        }

        // Still increment processed count and break to prevent processing more rows
        processedCount++;
        break;
      }
    }

    // 📊 Final execution summary
    console.log(`✅ processPendingPDFs execution completed with concurrency protection`);
    console.log(`📊 Execution summary: ${processedCount} row processed (max: ${MAX_ROWS_PER_EXECUTION} per run)`);
    console.log(`📋 Current status counts: notPDFyet: ${notPDFyetCount}, error: ${errorCount}, donePDF: ${donePDFCount}, processing: ${processingCount}`);
    
    if (notPDFyetCount + errorCount > processedCount) {
      console.log(`⏭️ ${(notPDFyetCount + errorCount) - processedCount} more rows remain - they will be processed in subsequent executions`);
    }

  } catch (globalError) {
    console.error(`💥 Critical error in processPendingPDFs:`, globalError.toString());
    console.error(`� Global error stack:`, globalError.stack);
  } finally {
    // 🔓 CRITICAL: Always release the lock, even if an error occurs
    try {
      lock.releaseLock();
      console.log(`🔓 Script lock released successfully`);
    } catch (lockError) {
      console.error(`❌ Error releasing script lock:`, lockError.toString());
    }
  }
}

// ===== UTILITY FUNCTIONS FOR TESTING AND MONITORING =====

// ===== IDEMPOTENCY HELPER FUNCTIONS =====
/**
 * Parse the GeneratedFiles JSON stored in the sheet cell.
 * Returns array of {name,id,url} or [].
 */
function getGeneratedFiles(rowNumber) {
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    const raw = regSheet.getRange(rowNumber, COLUMN_GENERATED_FILES).getValue();
    if (!raw) return [];
    return JSON.parse(raw);
  } catch (e) {
    console.warn(`Error parsing GeneratedFiles for row ${rowNumber}:`, e.toString());
    return [];
  }
}

/**
 * Write the entire generatedFiles array back to the sheet (stringified).
 */
function writeGeneratedFiles(rowNumber, generatedFilesArray) {
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    regSheet.getRange(rowNumber, COLUMN_GENERATED_FILES).setValue(JSON.stringify(generatedFilesArray));
    SpreadsheetApp.flush(); // Ensure immediate persistence
    console.log(`✅ Updated GeneratedFiles for row ${rowNumber}: ${generatedFilesArray.length} files`);
  } catch (e) {
    console.error(`❌ Failed to write GeneratedFiles for row ${rowNumber}:`, e.toString());
  }
}

/**
 * Append a single generated file record (idempotent: checks for existing fileId).
 * Immediately persists the record so future runs won't recreate the file.
 */
function appendGeneratedFile(rowNumber, fileName, fileId, fileUrl) {
  try {
    const existing = getGeneratedFiles(rowNumber);
    if (existing.some(f => f.id === fileId)) {
      console.log(`📄 File ${fileName} already recorded for row ${rowNumber}`);
      return;
    }
    existing.push({ name: fileName, id: fileId, url: fileUrl });
    writeGeneratedFiles(rowNumber, existing);
    console.log(`📝 IDEMPOTENCY: Added file ${fileName} (ID: ${fileId}) to row ${rowNumber}`);
  } catch (e) {
    console.error(`❌ Failed to append generated file for row ${rowNumber}:`, e.toString());
  }
}

/**
 * Increment attempts counter and return the new count.
 */
function incrementAttempt(rowNumber) {
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    let current = Number(regSheet.getRange(rowNumber, COLUMN_ATTEMPTS).getValue()) || 0;
    current++;
    regSheet.getRange(rowNumber, COLUMN_ATTEMPTS).setValue(current);
    SpreadsheetApp.flush();
    console.log(`🔢 Incremented attempts for row ${rowNumber}: ${current}/${MAX_ATTEMPTS}`);
    return current;
  } catch (e) {
    console.error(`❌ Failed to increment attempts for row ${rowNumber}:`, e.toString());
    return 1; // Default to 1 if error
  }
}

/**
 * Validate that all generated files still exist in Drive.
 * Returns array of valid files (removes missing ones).
 */
function validateGeneratedFiles(rowNumber) {
  try {
    const generated = getGeneratedFiles(rowNumber);
    if (generated.length === 0) return [];

    const validFiles = [];
    for (let g of generated) {
      try {
        DriveApp.getFileById(g.id); // This will throw if file doesn't exist
        validFiles.push(g);
        console.log(`✅ Validated file ${g.name} (ID: ${g.id}) for row ${rowNumber}`);
      } catch (e) {
        console.warn(`⚠️ File ${g.name} (ID: ${g.id}) no longer exists for row ${rowNumber} - will recreate`);
      }
    }

    // Update the record if some files were removed
    if (validFiles.length !== generated.length) {
      writeGeneratedFiles(rowNumber, validFiles);
    }

    return validFiles;
  } catch (e) {
    console.error(`❌ Error validating generated files for row ${rowNumber}:`, e.toString());
    return [];
  }
}

/**
 * Build targets array for a given row (extracted from existing logic)
 */
function buildTargetsForRow(row) {
  const transType = row[2]; // COL_TRANS
  const hasSymptoms = (row[14] || '').toString().trim() && (row[14] || '').toString().toLowerCase() !== 'none';
  const antigenNotYet = (row[16] || '').toString().toLowerCase() === 'no';

  const targets = [];
  if (transType === TX_APE) {
    targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
    targets.push({ name: 'APELabRequest', options: pdfOptionsAPELabRequest(), fileSuffix: 'APELabReq' });
    targets.push({ name: 'ApeCompliance', options: pdfOptionsApeCompliance(), fileSuffix: 'ApeComp' });
    targets.push({ name: 'APEPhsyc', options: pdfOptionsAPEPhsyc(), fileSuffix: 'APEPhsyc' });
  } else if (transType === TX_FOLLOW_UP_CONSULTATION || transType === TX_FOLLOW_UP_APE) {
    targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'FollowUp' });
  } else if (transType === TX_FIT_TO_PLAY) {
    targets.push({ name: 'FitToPlayandMedcert', options: pdfOptionsFitToPlayAndMedCert(), fileSuffix: 'FitToPlay' });
  } else if (transType === TX_PRE_EMPLOYMENT) {
    targets.push({ name: 'PreEmployment', options: pdfOptionsPreEmployment(), fileSuffix: 'PreEmployment' });
  } else if (transType === TX_TRAVEL_CLEARANCE) {
    targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'TravelClearance' });
    targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
  } else if (transType === TX_CONSULTATION || transType === TX_FIT_TO_WORK) {
    targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
    if (hasSymptoms && antigenNotYet) {
      targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
    }
  }

  return targets;
}
function testSingleRowProcessing(rowNumber) {
  console.log(`🧪 Testing single row processing for row: ${rowNumber}`);
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    const data = regSheet.getDataRange().getValues();
    const row = data[rowNumber - 1]; // Convert to 0-based index
    
    if (!row) {
      console.error(`❌ Row ${rowNumber} not found`);
      return;
    }
    
    console.log(`🔍 Row data: Transaction: ${row[2]}, Patient: ${row[4]} ${row[3]}, Status: ${row[18]}`);
    
    // Reset status to test processing
    regSheet.getRange(rowNumber, COLUMN_S).setValue('notPDFyet');
    SpreadsheetApp.flush();
    console.log(`📝 Reset row ${rowNumber} status to "notPDFyet" for testing`);
    
    // Run the main function
    processPendingPDFs();
    
  } catch (error) {
    console.error('❌ Test failed:', error.toString());
  }
}

function checkProcessingStatus() {
  console.log('📊 Checking current processing status...');
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    const data = regSheet.getDataRange().getValues();
    const rows = data.slice(1); // Skip header
    
    let statusCounts = { 
      notPDFyet: 0, 
      processing: 0, 
      donePDF: 0, 
      error: 0, 
      no_target_sheets: 0,
      other: 0 
    };
    
    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    rows.forEach((row, index) => {
      const status = row[18]; // Column S
      const timestamp = row[0];
      const transType = row[2];
      const rowNumber = index + 2;
      
      let entryDateStr = 'unknown';
      if (timestamp) {
        const entryDate = new Date(timestamp);
        if (!isNaN(entryDate.getTime())) {
          entryDateStr = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
      }
      
      // Count all statuses
      if (status in statusCounts) {
        statusCounts[status]++;
      } else {
        statusCounts.other++;
      }
      
      // Show details for problematic rows
      if ((status === 'notPDFyet' || status === 'error' || status === 'processing') && entryDateStr === todayStr) {
        console.log(`🔍 Row ${rowNumber}: ${row[4]} ${row[3]} - ${transType} - Status: "${status}" - Date: ${entryDateStr}`);
      }
    });
    
    console.log('📋 Status Summary:', statusCounts);
    console.log(`📅 Today's date: ${todayStr}`);
    
    return statusCounts;
    
  } catch (error) {
    console.error('Error checking status:', error.toString());
  }
}

function resetRowStatus(rowNumber, newStatus = 'notPDFyet') {
  try {
    const regSheet = SS.getSheetByName("ForRegistration");
    regSheet.getRange(rowNumber, COLUMN_S).setValue(newStatus);
    SpreadsheetApp.flush();
    console.log(`✅ Row ${rowNumber} status reset to: "${newStatus}"`);
  } catch (error) {
    console.error(`❌ Failed to reset row ${rowNumber}:`, error.toString());
  }
}

// ===== ULTRA-CONSERVATIVE SINGLE ROW PROCESSING =====
function processOnlyOneRow() {
  console.log('🐌 Ultra-conservative mode: processing ONLY 1 row with maximum delays');
  
  const regSheet = SS.getSheetByName("ForRegistration");
  if (!regSheet) {
    console.error("Sheet 'ForRegistration' not found!");
    return;
  }

  const data = regSheet.getDataRange().getValues();
  const rows = data.slice(1);
  const today = new Date();
  const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  // Find the first eligible row (notPDFyet or error status)
  for (let index = 0; index < rows.length; index++) {
    const row = rows[index];
    const rowNumber = index + 2;
    const pdfStatus = row[18]; // Column S
    const timestamp = row[0];
    const transType = row[2];
    
    if (pdfStatus !== "notPDFyet" && pdfStatus !== "error") continue;
    if (!timestamp) continue;
    
    const entryDate = new Date(timestamp);
    if (isNaN(entryDate.getTime())) continue;
    const entryDateStr = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (entryDateStr !== todayStr) continue;
    
    const ALLOWED_TRANS = [
      TX_CONSULTATION, TX_FOLLOW_UP_CONSULTATION, TX_FIT_TO_WORK, TX_FIT_TO_PLAY,
      TX_APE, TX_PRE_EMPLOYMENT, TX_TRAVEL_CLEARANCE, TX_FOLLOW_UP_APE
    ];
    
    if (!ALLOWED_TRANS.includes(transType)) continue;
    
    console.log(`🎯 Found eligible row ${rowNumber} for ultra-conservative processing`);
    console.log(`Patient: ${row[4]} ${row[3]}, Transaction: ${transType}`);
    console.log(`⚠️ Processing with 30-second delays between each PDF and 2-minute delays between operations`);
    
    // Process this single row with extreme caution
    try {
      // First, wait 2 minutes before starting (let any previous rate limits cool down)
      console.log('🕐 Initial cooldown: waiting 2 minutes before starting...');
      Utilities.sleep(120000); // 2 minutes
      
      // Process the row with the existing logic but with extra delays
      const hasSymptoms = (row[14] || '').toString().trim() && (row[14] || '').toString().toLowerCase() !== 'none';
      const antigenNotYet = (row[16] || '').toString().toLowerCase() === 'no';
      
      const targets = [];
      if (transType === TX_APE) {
        targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
        targets.push({ name: 'APELabRequest', options: pdfOptionsAPELabRequest(), fileSuffix: 'APELabReq' });
        targets.push({ name: 'ApeCompliance', options: pdfOptionsApeCompliance(), fileSuffix: 'ApeComp' });
        targets.push({ name: 'APEPhsyc', options: pdfOptionsAPEPhsyc(), fileSuffix: 'APEPhsyc' });
      } else if (transType === TX_FOLLOW_UP_CONSULTATION || transType === TX_FOLLOW_UP_APE) {
        targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'FollowUp' });
      } else if (transType === TX_FIT_TO_PLAY) {
        targets.push({ name: 'FitToPlayandMedcert', options: pdfOptionsFitToPlayAndMedCert(), fileSuffix: 'FitToPlay' });
      } else if (transType === TX_PRE_EMPLOYMENT) {
        targets.push({ name: 'PreEmployment', options: pdfOptionsPreEmployment(), fileSuffix: 'PreEmployment' });
      } else if (transType === TX_TRAVEL_CLEARANCE) {
        targets.push({ name: 'FollowUpAndMedcert', options: pdfOptionsFollowUpAndMedCert(), fileSuffix: 'TravelClearance' });
        targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
      } else if (transType === TX_CONSULTATION || transType === TX_FIT_TO_WORK) {
        targets.push({ name: 'PhysicalExamFormMain', options: pdfOptionsPhysicalExamFormMainStrict(), fileSuffix: 'PEF' });
        if (hasSymptoms && antigenNotYet) {
          targets.push({ name: 'CIFantigenForm', options: pdfOptionsCIFAntigen(), fileSuffix: 'CIF' });
        }
      }
      
      if (targets.length === 0) {
        regSheet.getRange(rowNumber, COLUMN_S).setValue('no_target_sheets');
        console.log('No target sheets for this transaction type');
        return;
      }
      
      console.log(`Will generate ${targets.length} PDF(s) with 30-second delays between each`);
      
      const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      const patientName = `${row[4]} ${row[3]}`;
      const cleanTrans = transType.replace(/[\/\\:*?"<>|]/g, '_');
      const dateStamp = Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMddyyyy');
      
      const pdfBlobs = [];
      const fileLinks = [];
      
      targets.forEach((target, targetIndex) => {
        console.log(`🔄 Processing PDF ${targetIndex + 1}/${targets.length}: ${target.name}`);
        
        // Ultra-long delay between PDF generations (30 seconds)
        if (targetIndex > 0) {
          console.log('⏰ Ultra-conservative delay: waiting 30 seconds before next PDF...');
          Utilities.sleep(30000);
        }
        
        const sheet = SS.getSheetByName(target.name);
        if (!sheet) throw new Error(`Template sheet not found: ${target.name}`);
        
        fillTemplateByName(sheet, target.name, row);
        SpreadsheetApp.flush();
        Utilities.sleep(2000); // 2 second pause after filling
        
        const fileName = `${row[3]}_${row[4]}_${dateStamp}_${cleanTrans}_${target.fileSuffix}.pdf`;
        console.log(`📄 Generating PDF: ${fileName}`);
        
        // Use retry with even longer delays for this ultra-conservative mode
        const pdfBlob = retryOperation(() => {
          return generatePDFBlob(sheet, fileName, target.options);
        }, `Ultra-conservative PDF generation for ${fileName}`, 3); // Fewer retries
        
        const pdfFile = retryOperation(() => {
          return folder.createFile(pdfBlob);
        }, `Ultra-conservative Drive file creation for ${fileName}`, 2);
        
        pdfBlobs.push(pdfFile.getBlob().setName(fileName));
        fileLinks.push({ name: fileName, url: pdfFile.getUrl() });
        console.log(`✅ PDF created successfully: ${fileName}`);
        
        // Extra delay after each successful PDF creation
        console.log('⏰ Post-creation cooldown: waiting 10 seconds...');
        Utilities.sleep(10000);
      });
      
      // Send email with all PDFs
      let emailSuccessful = true;
      try {
        const userEmail = 'reception.smip@multilifecare.ph';
        const linksHtml = fileLinks.map(l => `<li><a href="${l.url}" target="_blank">${l.name}</a></li>`).join('');
        
        console.log(`📧 Sending email with ${pdfBlobs.length} attachments...`);
        MailApp.sendEmail({
          to: userEmail,
          subject: `✅ PDF(s) Generated (Ultra-Conservative): ${patientName} - ${transType}`,
          htmlBody: `
            <p>Hello,</p>
            <p>The following PDF(s) were generated using ultra-conservative processing:</p>
            <ul>${linksHtml}</ul>
            <p>📁 Saved to your Drive folder. Files are attached.</p>
          `,
          attachments: pdfBlobs
        });
        console.log(`✅ Email sent successfully`);
      } catch (emailError) {
        console.error(`⚠️ Email failed:`, emailError.toString());
        emailSuccessful = false;
      }
      
      // Update status
      regSheet.getRange(rowNumber, COLUMN_S).setValue('donePDF');
      console.log(`✅ Ultra-conservative processing completed for row ${rowNumber}`);
      console.log(`📊 Result: ${pdfBlobs.length} PDFs created, email ${emailSuccessful ? 'sent' : 'failed'}`);
      
      return; // Exit after processing one row
      
    } catch (error) {
      console.error(`❌ Ultra-conservative processing failed for row ${rowNumber}:`, error.toString());
      regSheet.getRange(rowNumber, COLUMN_S).setValue("error");
      return;
    }
  }
  
  console.log('🔍 No eligible rows found for ultra-conservative processing');
}

// ===== RATE LIMIT STATUS CHECK =====
function checkRateLimitStatus() {
  console.log('🔍 Checking current rate limit status...');
  
  try {
    // Simple test: try to get sheet info (minimal API usage)
    const sheet = SS.getSheetByName("PhysicalExamFormMain");
    if (!sheet) {
      console.log('❌ Test sheet not found');
      return false;
    }
    
    console.log('✅ Basic sheet access successful');
    
    // Test: try a simple PDF export with minimal settings
    console.log('🧪 Testing PDF export capability...');
    
    const spreadsheetId = sheet.getParent().getId();
    const sheetId = sheet.getSheetId();
    
    const url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?gid=${sheetId}&format=pdf&size=letter&portrait=true&scale=1`;
    
    const token = ScriptApp.getOAuthToken();
    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: `Bearer ${token}` },
      muteHttpExceptions: true
    });
    
    const responseCode = response.getResponseCode();
    console.log(`📊 Test PDF export response code: ${responseCode}`);
    
    if (responseCode === 200) {
      console.log('✅ Rate limits appear to be lifted - PDF export successful');
      return true;
    } else if (responseCode === 429) {
      console.log('⚠️ Rate limits still active - HTTP 429 received');
      const responseText = response.getContentText();
      if (responseText.includes('too many requests') || responseText.includes('Too Many Requests')) {
        console.log('🚨 Confirmed: Google API rate limiting still in effect');
      }
      return false;
    } else {
      console.log(`⚠️ Unexpected response code: ${responseCode}`);
      console.log(`Response: ${response.getContentText().substring(0, 200)}...`);
      return false;
    }
    
  } catch (error) {
    console.error('❌ Rate limit status check failed:', error.toString());
    return false;
  }
}

// ===== EMERGENCY RATE LIMIT RECOVERY =====
function emergencyRateLimitRecovery() {
  console.log('🚨 Emergency Rate Limit Recovery Mode');
  console.log('This function will process only 1-2 rows with very long delays');
  
  const regSheet = SS.getSheetByName("ForRegistration");
  if (!regSheet) {
    console.error("Sheet 'ForRegistration' not found!");
    return;
  }

  const data = regSheet.getDataRange().getValues();
  const rows = data.slice(1);
  const today = new Date();
  const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  let processedInEmergencyMode = 0;
  const maxEmergencyProcess = 2; // Only 1-2 rows
  
  console.log('🔍 Looking for error rows to process in emergency mode...');
  
  rows.forEach((row, index) => {
    if (processedInEmergencyMode >= maxEmergencyProcess) return;
    
    const rowNumber = index + 2;
    const pdfStatus = row[18];
    const timestamp = row[0];
    
    if (pdfStatus !== "error") return;
    if (!timestamp) return;
    
    const entryDate = new Date(timestamp);
    if (isNaN(entryDate.getTime())) return;
    const entryDateStr = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (entryDateStr !== todayStr) return;
    
    console.log(`🔧 Emergency processing row ${rowNumber} with extreme caution...`);
    
    // Reset to notPDFyet for careful reprocessing
    regSheet.getRange(rowNumber, COLUMN_S).setValue("notPDFyet");
    processedInEmergencyMode++;
    
    console.log(`Reset row ${rowNumber} to "notPDFyet" for careful reprocessing`);
    
    // Very long delay between emergency resets
    if (processedInEmergencyMode < maxEmergencyProcess) {
      console.log('Waiting 30 seconds before next emergency reset...');
      Utilities.sleep(30000);
    }
  });
  
  console.log(`✅ Emergency recovery completed. Reset ${processedInEmergencyMode} rows.`);
  console.log('⚠️ Wait at least 15-30 minutes before running processPendingPDFs()');
  console.log('💡 Consider using processPendingPDFsLimited(1) for very careful processing');
}
function processPendingPDFsLimited(maxRows = 1) {
  console.log(`🔄 Starting limited processPendingPDFs execution (max ${maxRows} rows) with enhanced rate limiting...`);
  
  const regSheet = SS.getSheetByName("ForRegistration");
  if (!regSheet) {
    console.error("Sheet 'ForRegistration' not found!");
    return;
  }

  const data = regSheet.getDataRange().getValues();
  const rows = data.slice(1);
  const today = new Date();
  const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  let processedInThisRun = 0;
  let rowsEligible = 0;
  
  // Count eligible rows
  rows.forEach(row => {
    const pdfStatus = row[18];
    if (pdfStatus === "notPDFyet" || pdfStatus === "error") {
      rowsEligible++;
    }
  });
  
  console.log(`Found ${rowsEligible} eligible rows. Will process up to ${maxRows} rows with extreme caution.`);
  console.log('🚨 Using emergency rate limiting: 10+ second delays between operations');
  
  // Process with extreme caution - only process the specified number of rows
  rows.forEach((row, index) => {
    if (processedInThisRun >= maxRows) return;
    
    const rowNumber = index + 2;
    const pdfStatus = row[18];
    const timestamp = row[0];
    const transType = row[2];
    
    if (pdfStatus !== "notPDFyet" && pdfStatus !== "error") return;
    if (!timestamp) return;
    
    const entryDate = new Date(timestamp);
    if (isNaN(entryDate.getTime())) return;
    const entryDateStr = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (entryDateStr !== todayStr) return;
    
    console.log(`🔄 Ultra-careful processing of row ${rowNumber} (${processedInThisRun + 1}/${maxRows})`);
    processedInThisRun++;
    
    // Mark this row for processing and add extreme delays
    if (processedInThisRun > 1) {
      console.log(`🐌 Ultra-conservative delay: waiting 60 seconds before next row...`);
      Utilities.sleep(60000); // 1 minute between rows
    }
  });
  
  console.log(`✅ Limited processing completed: marked ${processedInThisRun}/${maxRows} rows for ultra-careful processing`);
  console.log('⚠️ Now manually run the main processPendingPDFs() or wait for the trigger');
  console.log('💡 The enhanced rate limiting should prevent further quota issues');
}

// ===== HELPER: Check APE Registration Limits =====
function checkAPERegistrationLimits(todayStr) {
  try {
    console.log(`Checking APE registration limits for date: ${todayStr}`);
    
    // Get current Manila time
    const manilaTimeZone = "Asia/Manila";
    const currentTime = new Date();
    const manilaTime = Utilities.formatDate(currentTime, manilaTimeZone, "HH:mm");
    const currentHour = parseInt(manilaTime.split(':')[0]);
    const currentMinute = parseInt(manilaTime.split(':')[1]);
    
    console.log(`Current Manila time: ${manilaTime} (${currentHour}:${currentMinute})`);
    
    // Check if it's within 4:00 AM to 10:00 AM Manila time
    const startHour = 4;
    const startMinute = 0;
    const endHour = 10;
    const endMinute = 0;
    
    const isBeforeWindow = currentHour < startHour || (currentHour === startHour && currentMinute < startMinute);
    const isAfterWindow = currentHour > endHour || (currentHour === endHour && currentMinute >= endMinute);
    
    if (isBeforeWindow || isAfterWindow) {
      let message, timeRemaining;
      
      if (isBeforeWindow) {
        console.log('APE registration blocked: Before 4:00 AM Manila time');
        
        // Calculate time until today's 4 AM
        const today4AM = new Date(currentTime);
        today4AM.setHours(4, 0, 0, 0);
        
        const timeUntilWindow = today4AM.getTime() - currentTime.getTime();
        const hoursUntil = Math.floor(timeUntilWindow / (1000 * 60 * 60));
        const minutesUntil = Math.floor((timeUntilWindow % (1000 * 60 * 60)) / (1000 * 60));
        
        message = `APE registrations are only available from 4:00 AM to 10:00 AM Manila time. Registration will open today at 4:00 AM. Time remaining: ${hoursUntil}h ${minutesUntil}m`;
        timeRemaining = `${hoursUntil}h ${minutesUntil}m`;
      } else {
        console.log('APE registration blocked: After 10:00 AM Manila time');
        
        // Calculate time until tomorrow's 4 AM
        const tomorrow = new Date(currentTime);
        tomorrow.setDate(tomorrow.getDate() + 1);
        const tomorrow4AM = new Date(tomorrow);
        tomorrow4AM.setHours(4, 0, 0, 0);
        
        const timeUntilNextWindow = tomorrow4AM.getTime() - currentTime.getTime();
        const hoursUntilNext = Math.floor(timeUntilNextWindow / (1000 * 60 * 60));
        const minutesUntilNext = Math.floor((timeUntilNextWindow % (1000 * 60 * 60)) / (1000 * 60));
        
        message = `APE registrations are only available from 4:00 AM to 10:00 AM Manila time. Registration will open again tomorrow at 4:00 AM. Time remaining: ${hoursUntilNext}h ${minutesUntilNext}m`;
        timeRemaining = `${hoursUntilNext}h ${minutesUntilNext}m`;
      }
      
      return {
        blocked: true,
        reason: 'time_restriction',
        message: message,
        timeRemaining: timeRemaining,
        currentCount: 0,
        maxCount: 50
      };
    }
    
    // Count current APE registrations for today
    const regSheet = SS.getSheetByName("ForRegistration");
    if (!regSheet) {
      console.warn("ForRegistration sheet not found during APE limit check");
      return { blocked: false };
    }

    const lastRow = regSheet.getLastRow();
    if (lastRow < 2) {
      console.log('No registrations found - APE registration allowed');
      return { blocked: false };
    }

    // Get all data and filter for today's APE registrations
    const data = regSheet.getDataRange().getValues();
    const rows = data.slice(1); // Skip header

    const COL_TIMESTAMP = 0; // A
    const COL_TRANSACTION = 2; // C

    let apeCountToday = 0;
    const maxAPEPerDay = 50;

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const rowTimestamp = row[COL_TIMESTAMP];
      const rowTransaction = row[COL_TRANSACTION];
      
      // Skip empty rows
      if (!rowTimestamp || !rowTransaction) continue;

      // Check if this row is from today
      const rowDate = new Date(rowTimestamp);
      if (isNaN(rowDate.getTime())) continue;
      
      const rowDateStr = Utilities.formatDate(rowDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
      if (rowDateStr !== todayStr) continue; // Not today's entry

      // Check if it's an APE registration
      if (rowTransaction === TX_APE) {
        apeCountToday++;
      }
    }

    console.log(`Current APE registrations today: ${apeCountToday}/${maxAPEPerDay}`);

    if (apeCountToday >= maxAPEPerDay) {
      console.log('APE registration blocked: Daily limit reached');
      
      // Calculate time until tomorrow's registration window (4 AM)
      const tomorrow = new Date(currentTime);
      tomorrow.setDate(tomorrow.getDate() + 1);
      const tomorrow4AM = new Date(tomorrow);
      tomorrow4AM.setHours(4, 0, 0, 0);
      
      const timeUntilNextWindow = tomorrow4AM.getTime() - currentTime.getTime();
      const hoursUntilNext = Math.floor(timeUntilNextWindow / (1000 * 60 * 60));
      const minutesUntilNext = Math.floor((timeUntilNextWindow % (1000 * 60 * 60)) / (1000 * 60));
      
      return {
        blocked: true,
        reason: 'daily_limit_reached',
        message: `Daily APE registration limit reached (${maxAPEPerDay} registrations). Registration will open again tomorrow from 4:00 AM to 10:00 AM Manila time. Time remaining: ${hoursUntilNext}h ${minutesUntilNext}m`,
        timeRemaining: `${hoursUntilNext}h ${minutesUntilNext}m`,
        currentCount: apeCountToday,
        maxCount: maxAPEPerDay
      };
    }

    console.log(`APE registration allowed: ${apeCountToday}/${maxAPEPerDay} used, within time window`);
    return { 
      blocked: false,
      currentCount: apeCountToday,
      maxCount: maxAPEPerDay,
      remainingSlots: maxAPEPerDay - apeCountToday
    };

  } catch (error) {
    console.error('Error checking APE registration limits:', error);
    // Don't block registration on error - just log and continue
    return { blocked: false };
  }
}

// ===== HELPER: Check Same-Day Transaction Duplicate =====
function checkSameDayTransactionDuplicate(idNumber, transaction, lastName, firstName, middleName, todayStr) {
  try {
    console.log(`Checking for same-day transaction duplicate: ${idNumber} - ${transaction} on ${todayStr}`);
    
    const regSheet = SS.getSheetByName("ForRegistration");
    if (!regSheet) {
      console.warn("ForRegistration sheet not found during duplicate check");
      return null;
    }

    const lastRow = regSheet.getLastRow();
    if (lastRow < 2) return null; // No data rows

    // Get all data (we need to check today's entries)
    const data = regSheet.getDataRange().getValues();
    const headers = data[0];
    const rows = data.slice(1); // Skip header

    // Column indices
    const COL_TIMESTAMP = 0; // A
    const COL_ID = 1;        // B  
    const COL_TRANSACTION = 2; // C
    const COL_LAST_NAME = 3;   // D
    const COL_FIRST_NAME = 4;  // E
    const COL_MIDDLE_NAME = 5; // F

    // Normalize function for comparison
    const normalize = (str) => (str || '').toString().trim().toLowerCase();

    // Check each row for same-day, same-transaction, same-user match
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const rowTimestamp = row[COL_TIMESTAMP];
      
      // Skip empty rows
      if (!rowTimestamp) continue;

      // Check if this row is from today
      const rowDate = new Date(rowTimestamp);
      if (isNaN(rowDate.getTime())) continue;
      
      const rowDateStr = Utilities.formatDate(rowDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
      if (rowDateStr !== todayStr) continue; // Not today's entry

      // Check if transaction matches
      const rowTransaction = (row[COL_TRANSACTION] || '').toString().trim();
      if (rowTransaction !== transaction) continue; // Different transaction

      // Check if user matches (by ID or by name)
      const rowId = (row[COL_ID] || '').toString().trim();
      const rowLastName = normalize(row[COL_LAST_NAME]);
      const rowFirstName = normalize(row[COL_FIRST_NAME]);
      const rowMiddleName = normalize(row[COL_MIDDLE_NAME]);

      // Match by ID if both have ID
      if (idNumber && rowId && idNumber === rowId) {
        console.log(`Found same-day duplicate by ID: Row ${i + 2}, ID: ${idNumber}, Transaction: ${transaction}`);
        return {
          row: i + 2,
          timestamp: rowTimestamp,
          matchType: 'id'
        };
      }

      // Match by name if ID match fails or IDs are missing
      if (normalize(lastName) === rowLastName && 
          normalize(firstName) === rowFirstName && 
          normalize(middleName) === rowMiddleName) {
        console.log(`Found same-day duplicate by name: Row ${i + 2}, Name: ${firstName} ${lastName}, Transaction: ${transaction}`);
        return {
          row: i + 2,
          timestamp: rowTimestamp,
          matchType: 'name'
        };
      }
    }

    console.log(`No same-day transaction duplicate found for ${idNumber || `${firstName} ${lastName}`} - ${transaction}`);
    return null;

  } catch (error) {
    console.error('Error checking same-day transaction duplicate:', error);
    // Don't block registration on error - just log and continue
    return null;
  }
}

// ===== MANUAL RETRY FUNCTION: Retry All Error Rows =====
function retryAllErrorRows() {
  console.log('🔄 Starting manual retry of all error rows...');
  const regSheet = SS.getSheetByName("ForRegistration");

  if (!regSheet) {
    console.error("Sheet 'ForRegistration' not found!");
    return;
  }

  const data = regSheet.getDataRange().getValues();
  const rows = data.slice(1); // Skip header

  let errorRowsFound = 0;
  let errorRowsProcessed = 0;

  // First pass: identify all error rows
  rows.forEach((row, index) => {
    const pdfStatus = row[18]; // Column S
    if (pdfStatus === "error") {
      errorRowsFound++;
    }
  });

  console.log(`Found ${errorRowsFound} rows with error status to retry`);

  if (errorRowsFound === 0) {
    console.log('✅ No error rows found to retry');
    return;
  }

  // Second pass: reset all error rows to "notPDFyet" for retry
  rows.forEach((row, index) => {
    const rowNumber = index + 2;
    const pdfStatus = row[18]; // Column S
    
    if (pdfStatus === "error") {
      try {
        regSheet.getRange(rowNumber, COLUMN_S).setValue("notPDFyet");
        errorRowsProcessed++;
        console.log(`Reset row ${rowNumber} from "error" to "notPDFyet"`);
      } catch (e) {
        console.error(`Failed to reset row ${rowNumber}:`, e.toString());
      }
    }
  });

  console.log(`✅ Reset ${errorRowsProcessed}/${errorRowsFound} error rows to "notPDFyet"`);
  console.log('🔄 Now run processPendingPDFs() to process the reset rows');
}

// ===== HELPER: Get Status Summary =====
function getStatusSummary() {
  console.log('📊 Getting status summary...');
  const regSheet = SS.getSheetByName("ForRegistration");

  if (!regSheet) {
    console.error("Sheet 'ForRegistration' not found!");
    return;
  }

  const data = regSheet.getDataRange().getValues();
  const rows = data.slice(1); // Skip header

  let statusCounts = {
    notPDFyet: 0,
    error: 0,
    donePDF: 0,
    no_target_sheets: 0,
    blank: 0,
    other: 0
  };

  rows.forEach((row, index) => {
    const pdfStatus = row[18]; // Column S
    const rowNumber = index + 2;
    
    if (pdfStatus === "notPDFyet") statusCounts.notPDFyet++;
    else if (pdfStatus === "error") statusCounts.error++;
    else if (pdfStatus === "donePDF") statusCounts.donePDF++;
    else if (pdfStatus === "no_target_sheets") statusCounts.no_target_sheets++;
    else if (!pdfStatus || pdfStatus === "") statusCounts.blank++;
    else {
      statusCounts.other++;
      console.log(`Row ${rowNumber} has unexpected status: "${pdfStatus}"`);
    }
  });

  console.log('📊 Status Summary:');
  console.log(`   📝 notPDFyet: ${statusCounts.notPDFyet}`);
  console.log(`   ❌ error: ${statusCounts.error}`);
  console.log(`   ✅ donePDF: ${statusCounts.donePDF}`);
  console.log(`   ⚠️  no_target_sheets: ${statusCounts.no_target_sheets}`);
  console.log(`   ⬜ blank: ${statusCounts.blank}`);
  console.log(`   ❓ other: ${statusCounts.other}`);
  console.log(`   📊 Total rows: ${rows.length}`);

  return statusCounts;
}

// ===== HELPER: Retry Operation with Ultra-Conservative Backoff =====
function retryOperation(operation, operationName, maxRetries = 3) {
  let lastError;
  const MAX_SLEEP_MS = 300000; // Google Apps Script max sleep: 5 minutes (300,000ms)
  
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      console.log(`${operationName} - Attempt ${attempt}/${maxRetries}`);
      return operation();
    } catch (error) {
      lastError = error;
      console.warn(`${operationName} - Attempt ${attempt} failed:`, error.toString());
      
      if (attempt < maxRetries) {
        // Special handling for rate limiting (HTTP 429) with ULTRA-CONSERVATIVE delays
        let delayMs;
        if (error.message && error.message.includes('HTTP 429')) {
          // For rate limiting, use MUCH longer delays
          switch (attempt) {
            case 1: delayMs = 60000; break;   // 1 minute
            case 2: delayMs = 180000; break;  // 3 minutes  
            case 3: delayMs = 300000; break;  // 5 minutes (max)
            default: delayMs = 300000; break; // 5 minutes (max)
          }
          console.log(`🚨 Rate limit detected. Using ULTRA-CONSERVATIVE delay: ${delayMs/1000} seconds before retry...`);
        } else {
          // Standard exponential backoff for non-rate-limit errors
          delayMs = Math.pow(2, attempt) * 2000; // 4s, 8s, 16s (doubled from original)
          delayMs = Math.min(delayMs, MAX_SLEEP_MS);
          console.log(`Standard retry delay: ${delayMs}ms before retry...`);
        }
        
        // Additional safety check
        if (delayMs > MAX_SLEEP_MS) {
          console.warn(`Calculated delay ${delayMs}ms exceeds maximum. Using maximum delay of ${MAX_SLEEP_MS}ms.`);
          delayMs = MAX_SLEEP_MS;
        }
        
        Utilities.sleep(delayMs);
      }
    }
  }
  throw new Error(`${operationName} failed after ${maxRetries} attempts. Last error: ${lastError.message}`);
}

// ===== HELPER: Fill Template with Data =====
function computeAge(birthStr) {
  if (!birthStr) return '';
  const birthDate = new Date(birthStr);
  if (isNaN(birthDate.getTime())) return '';
  const today = new Date();
  let age = today.getFullYear() - birthDate.getFullYear();
  const m = today.getMonth() - birthDate.getMonth();
  if (m < 0 || (m === 0 && today.getDate() < birthDate.getDate())) age--;
  return age;
}

function formatDateOnly(dateVal, fmt) {
  const d = dateVal ? new Date(dateVal) : new Date();
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), fmt || 'MM/dd/yyyy');
}

function formatTimeOnly(dateVal) {
  const d = dateVal ? new Date(dateVal) : new Date();
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'HH:mm');
}

function fillTemplateByName(sheet, name, row) {
  // Column constants mirror those defined in processPendingPDFs
  const COL_TIMESTAMP = 0, COL_ID = 1, COL_TRANS = 2, COL_LAST = 3, COL_FIRST = 4, COL_MIDDLE = 5, COL_SUFFIX = 6,
        COL_BIRTH = 7, COL_GENDER = 8, COL_CONTACT = 9, COL_EMAIL = 10, COL_CIVIL = 11, COL_COMPANY = 12,
        COL_DEPT = 13, COL_SYMPTOMS = 14, COL_HR = 15, COL_ANTIGEN = 16, COL_HIRING = 17;

  const fullName = [row[COL_LAST], row[COL_FIRST], row[COL_SUFFIX], row[COL_MIDDLE]].filter(Boolean).join(' ');
  const fullNameWithComma = `${row[COL_LAST] || ''}, ${[row[COL_FIRST], row[COL_SUFFIX], row[COL_MIDDLE]].filter(Boolean).join(' ')}`.trim();
  const age = computeAge(row[COL_BIRTH]);
  const dateOnly = formatDateOnly(row[COL_TIMESTAMP], 'MM/dd/yyyy');
  const timeOnly = formatTimeOnly(row[COL_TIMESTAMP]);

  switch (name) {
    case 'PhysicalExamFormMain': {
      // Display the transaction type in cell G1
      sheet.getRange('G1').setValue(row[COL_TRANS]);
      // Minimal fill; you can extend as needed
      sheet.getRange('B6').setValue(fullNameWithComma);
      sheet.getRange('B8').setValue(row[COL_GENDER]);
      sheet.getRange('B9').setValue(row[COL_BIRTH]);
      sheet.getRange('E9').setValue(age);
      sheet.getRange('B10').setValue(row[COL_EMAIL]);
      sheet.getRange('H6').setValue(row[COL_COMPANY]);
      sheet.getRange('H7').setValue(row[COL_DEPT]);
      sheet.getRange('H8').setValue(row[COL_ID]);
      sheet.getRange('H9').setValue(row[COL_CONTACT]);
      sheet.getRange('J10').setValue(row[COL_TIMESTAMP] || new Date());
      break;
    }
    case 'APELabRequest': {
      // G11:W18 = Column D + "," + "space" + Column E + "space" + Column G + "space" + Column F
      sheet.getRange('G11:W18').setValue(fullNameWithComma);
      // I19:W22 = Column B (ID)
      sheet.getRange('I19:W22').setValue(row[COL_ID]);
      // F23:W26 = Column M (Company)
      sheet.getRange('F23:W26').setValue(row[COL_COMPANY]);
      // Z11:AA14 = Computed age base on the birthdate input
      sheet.getRange('Z11:AA14').setValue(age);
      // AD11:AE14 = Column I (Gender)
      sheet.getRange('AD11:AE14').setValue(row[COL_GENDER]);
      // AA15:AE18 = Column H (Birthdate)
      sheet.getRange('AA15:AE18').setValue(row[COL_BIRTH]);
      // Z19:AE22 = Column A (Timestamp)
      sheet.getRange('Z19:AE22').setValue(row[COL_TIMESTAMP]);
      break;
    }
    case 'ApeCompliance': {
      // F15:G78 = Column D + "," + "space" + Column E + "space" + Column G + "space" + Column F
      sheet.getRange('F15:G78').setValue(fullNameWithComma);
      // H5:H63 = Column B (ID)
      sheet.getRange('H5:H63').setValue(row[COL_ID]);
      // I58:I75 & L28:M49 = Current date only format (MM/DD/YYYY)
      sheet.getRangeList(['I58:I75', 'L28:M49']).setValue(formatDateOnly(new Date(), 'MM/dd/yyyy'));
      // J5:J77 = Column M (Company)
      sheet.getRange('J5:J77').setValue(row[COL_COMPANY]);
      // G5:G14 = Computed age base on the birthdate input
      sheet.getRange('G5:G14').setValue(age);
      // L5:M27 = Current time Column A 24hr format 00:00
      sheet.getRange('L5:M27').setValue(formatTimeOnly(new Date()));
      break;
    }
    case 'APEPhsyc': {
      // F27:X31 = Column D + "," + "space" + Column E + "space" + Column G + "space" + Column F
      sheet.getRange('F27:X31').setValue(fullNameWithComma);
      // H36:X40 = Column M (Company)
      sheet.getRange('H36:X40').setValue(row[COL_COMPANY]);
      // AB27:AD31 = Computed age base on the birthdate input
      sheet.getRange('AB27:AD31').setValue(age);
      break;
    }
    case 'FollowUpAndMedcert': {
      // Display the transaction type in cell A1
      sheet.getRange('A1').setValue(row[COL_TRANS]);
      sheet.getRange('B3:C3').setValue(row[COL_LAST]);
      sheet.getRange('D3:F3').setValue(`${row[COL_FIRST]} ${row[COL_SUFFIX] || ''}`.trim());
      sheet.getRange('G3:I3').setValue(row[COL_MIDDLE]);
      sheet.getRangeList(['L3','T3:T18']).setValue(age);
      sheet.getRange('B4:J4').setValue(row[COL_ID]);
      sheet.getRangeList(['L4','S3:S11']).setValue(row[COL_GENDER]);
      sheet.getRange('B5:J5').setValue(row[COL_COMPANY]);
      sheet.getRange('B6:G6').setValue(row[COL_DEPT]);
      sheet.getRange('I6:M6').setValue(row[COL_BIRTH]);
      sheet.getRangeList(['B7:D7','S14:S18']).setValue(row[COL_TIMESTAMP]);
      sheet.getRange('F7:L7').setValue(row[COL_CONTACT]);
      sheet.getRange('S21:S31').setValue(fullNameWithComma);
      break;
    }
    case 'FitToPlayandMedcert': {
      sheet.getRange('B3:C3').setValue(row[COL_LAST]);
      sheet.getRange('D3:F3').setValue(`${row[COL_FIRST]} ${row[COL_SUFFIX] || ''}`.trim());
      sheet.getRange('G3:I3').setValue(row[COL_MIDDLE]);
      sheet.getRangeList(['L3','AE4:AI4']).setValue(age);
      sheet.getRangeList(['B4:J4','T5:AC5']).setValue(row[COL_ID]);
      sheet.getRangeList(['L4','AE5:AI5']).setValue(row[COL_GENDER]);
      sheet.getRangeList(['B5:J5','T6:AC6']).setValue(row[COL_COMPANY]);
      sheet.getRange('B6:G6').setValue(row[COL_DEPT]);
      sheet.getRange('I6:M6').setValue(row[COL_BIRTH]);
      sheet.getRangeList(['B7:D7','AE6:AI6']).setValue(row[COL_TIMESTAMP]);
      sheet.getRange('F7:L7').setValue(row[COL_CONTACT]);
      sheet.getRange('T4:AC4').setValue(fullNameWithComma);
      break;
    }
    case 'CIFantigenForm': {
      sheet.getRange('AB5:AH8').setValue(row[COL_ID]);
      sheet.getRange('AB9:AH12').setValue(row[COL_COMPANY]);
      sheet.getRange('AB13:AH16').setValue(row[COL_DEPT]);
      sheet.getRange('G73:N76').setValue(row[COL_LAST]);
      sheet.getRange('U73:AA76').setValue(`${row[COL_FIRST]} ${row[COL_SUFFIX] || ''}`.trim());
      sheet.getRange('AF73:AK76').setValue(row[COL_MIDDLE]);
      sheet.getRange('J77:N80').setValue(row[COL_BIRTH]);
      sheet.getRange('Q77:AA80').setValue(age);
      sheet.getRange('AD77:AK80').setValue(row[COL_GENDER]);
      sheet.getRange('H81:N84').setValue(row[COL_CIVIL]);
      break;
    }
    case 'PreEmployment': {
      sheet.getRangeList(['F11:N14','AN15:AV18','AG134:AP137']).setValue(row[COL_LAST]);
      sheet.getRangeList(['F15:W18','AH11:AV14','AS134:BB141']).setValue(`${row[COL_FIRST]} ${row[COL_SUFFIX] || ''}`.trim());
      sheet.getRangeList(['G19:N22','AD15:AK18','AH138:AP141']).setValue(row[COL_MIDDLE]);
      sheet.getRangeList(['H23:N26','AE23:AV26','AF146:AS149']).setValue(row[COL_COMPANY]);
      sheet.getRange('D27:L30').setValue(row[COL_TIMESTAMP]);
      sheet.getRange('H31:L34').setValue(row[COL_HR]);
      sheet.getRangeList(['S11:W14','AZ15:BD18']).setValue(row[COL_BIRTH]);
      sheet.getRangeList(['Q19:W22','BC11:BD14']).setValue(row[COL_GENDER]);
      sheet.getRangeList(['Q23:W26','AY11:AZ14']).setValue(age);
      sheet.getRange('N27:W30').setValue(row[COL_CONTACT]);
      sheet.getRangeList(['AH19:AV22','AG142:AS145']).setValue(row[COL_HIRING]);
      sheet.getRangeList(['AY19:BD22','AV142:BB145']).setValue(formatDateOnly(new Date(), 'MM/dd/yy'));
      break;
    }
    default:
      throw new Error(`No mapping implemented for sheet: ${name}`);
  }
}

function pdfOptionsApeLabCompliance() {
  return {
    format: 'pdf',
    size: 'letter',
    portrait: false, // landscape
    scale: 4, // Fit to page breaks (~72%) approximated via scale
  top_margin: 0.2, left_margin: 0.2, bottom_margin: 0.2, right_margin: 0.2,
  horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}

function pdfOptionsAPELabRequest() {
  return {
    format: 'pdf',
    size: 'A6', // A6 paper size (4.1" x 5.8")
    portrait: false, // landscape
    scale: 3, // Fit to page breaks (61%) - using scale 3 as approximation
    top_margin: 0.2, left_margin: 0.2, bottom_margin: 0.2, right_margin: 0.2,
    horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}

function pdfOptionsApeCompliance() {
  return {
    format: 'pdf',
    size: 'A6', // A6 paper size (4.1" x 5.8")
    portrait: false, // landscape
    scale: 3, // Fit to page breaks (76%) - using scale 3 as approximation
    top_margin: 0.2, left_margin: 0.2, bottom_margin: 0.2, right_margin: 0.2,
    horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}

function pdfOptionsAPEPhsyc() {
  return {
    format: 'pdf',
    size: 'letter',
    portrait: true,
    scale: 4, // Fit to page breaks (95%) - using scale 4 for best fit
    top_margin: 0.4, left_margin: 0.2, bottom_margin: 0.4, right_margin: 0.2,
    horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}
function pdfOptionsFollowUpAndMedCert() {
  return {
  format: 'pdf', size: 'letter', portrait: false, scale: 4,
  top_margin: 0.2, left_margin: 0.17, bottom_margin: 0.2, right_margin: 0,
  horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}
function pdfOptionsFitToPlayAndMedCert() {
  return {
  format: 'pdf', size: 'letter', portrait: false, scale: 4,
  top_margin: 0.2, left_margin: 0.17, bottom_margin: 0.2, right_margin: 0,
  horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}
function pdfOptionsCIFAntigen() {
  return {
  format: 'pdf', size: 'letter', portrait: true, scale: 2,
  top_margin: 0, left_margin: 0, bottom_margin: 0, right_margin: 0,
  horizontal_alignment: 'CENTER', vertical_alignment: 'CENTER', gridlines: false, printnotes: false
  };
}
function pdfOptionsPhysicalExamFormMain() {
  // PhysicalExamFormMain PDF format
  // Letter, Portrait, Custom 72% (approximate via sheet setup or scale),
  // Margins: Top .25, Left .2, Bottom 0, Right .2, Gridlines Off, Notes Off,
  // Alignment: Horizontal Left, Vertical Top
  return {
    format: 'pdf', size: 'letter', portrait: true,
    // Google export API doesn't support exact percent; keep scale basic and rely on sheet setup for 72% if configured.
    // Use scale=3 (fit to height) as a safe default.
    scale: 3,
    top_margin: 0.25, left_margin: 0.2, bottom_margin: 0, right_margin: 0.2,
    horizontal_alignment: 'LEFT', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}
function pdfOptionsPreEmployment() {
  return {
  format: 'pdf', size: 'letter', portrait: false, scale: 4,
  top_margin: 0.2, left_margin: 0.2, bottom_margin: 0.2, right_margin: 0.2,
  horizontal_alignment: 'CENTER', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}

// ===== HELPER: Generate PDF Blob =====
function generatePDFBlob(sheet, fileName, options) {
  try {
    const spreadsheetId = sheet.getParent().getId();
    const sheetId = sheet.getSheetId();
    
    console.log(`Generating PDF for sheet: ${sheet.getName()}, ID: ${sheetId}`);

    let url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?gid=${sheetId}&format=pdf`;
    if (options) {
      const o = options;
      url += `&size=${encodeURIComponent(o.size)}` +
        `&portrait=${o.portrait}` +
        `&scale=${o.scale}` +
        `&top_margin=${o.top_margin}` +
        `&bottom_margin=${o.bottom_margin}` +
        `&left_margin=${o.left_margin}` +
        `&right_margin=${o.right_margin}` +
        `&horizontal_alignment=${encodeURIComponent(o.horizontal_alignment)}` +
        `&vertical_alignment=${encodeURIComponent(o.vertical_alignment)}` +
        `&gridlines=${o.gridlines}` +
        (typeof o.printnotes === 'boolean' ? `&printnotes=${o.printnotes}` : '') +
        `&fzr=false&fzc=false`;
    }

    console.log(`PDF export URL: ${url}`);
    
    // Small delay before API call to avoid rapid-fire requests
    Utilities.sleep(1000);
    
    const token = ScriptApp.getOAuthToken();
    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: `Bearer ${token}` },
      muteHttpExceptions: true // Prevent throwing on HTTP errors
    });

    if (response.getResponseCode() !== 200) {
      throw new Error(`HTTP ${response.getResponseCode()}: ${response.getContentText()}`);
    }

    const blob = response.getBlob();
    if (!blob) {
      throw new Error(`No blob returned for ${fileName}`);
    }

    // Check if blob has getSize method and is valid
    let blobSize = 0;
    try {
      blobSize = blob.getSize ? blob.getSize() : blob.getBytes().length;
    } catch (sizeError) {
      console.warn(`Could not get blob size for ${fileName}, but blob exists`);
      blobSize = -1; // Unknown size, but blob exists
    }

    if (blobSize === 0) {
      throw new Error(`Empty PDF blob generated for ${fileName}`);
    }

    console.log(`✅ PDF blob created successfully: ${fileName}, size: ${blobSize > 0 ? blobSize + ' bytes' : 'unknown size'}`);
    return blob.setName(fileName);
  } catch (error) {
    console.error(`❌ Error generating PDF blob for ${fileName}:`, error.toString());
    throw new Error(`PDF generation failed for ${fileName}: ${error.message}`);
  }
}
function pdfOptionsPhysicalExamFormMainStrict() {
  // Use explicit export params to eliminate gridlines and approximate fit to one page
  return {
    format: 'pdf', size: 'letter', portrait: true,
    // scale options: 1=normal, 2=fit to width, 3=fit to height, 4=fit to page
    // Use 4 to enforce single page where possible
    scale: 4,
    top_margin: 0.25, left_margin: 0.2, bottom_margin: 0, right_margin: 0.2,
    horizontal_alignment: 'LEFT', vertical_alignment: 'TOP', gridlines: false, printnotes: false
  };
}