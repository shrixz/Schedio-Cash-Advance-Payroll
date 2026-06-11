const SS = SpreadsheetApp.getActiveSpreadsheet();
const ROOT_FOLDER_ID = "17TOsdpd8YhfmlfeyUOj--B8qJMKqgopg"; // Change your folder ID here

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  template.scriptUrl = ScriptApp.getService().getUrl(); 
  return template.evaluate()
    .setTitle('Finance Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Added email parameter to fetch freshest Allowed Sites directly from the database
function getAppData(email) {
  const pSheet = SS.getSheetByName('Projects');
  const eSheet = SS.getSheetByName('Expenses');
  const rSheet = SS.getSheetByName('Replenishments');
  const cSheet = SS.getSheetByName('CashAdvances');
  const chkSheet = SS.getSheetByName('Check Logs');
  const uSheet = SS.getSheetByName('Users');
  
  let userAllowedSites = "";
  if (email && uSheet && uSheet.getLastRow() > 1) {
    const uData = uSheet.getDataRange().getValues();
    const uRow = uData.find(r => r[0].toString().toLowerCase() === email.toString().toLowerCase());
    if (uRow && uRow.length >= 7) {
      userAllowedSites = uRow[6] ? uRow[6].toString() : "";
    }
  }
  
  let projects = [];
  if (pSheet.getLastRow() > 1) {
    const pData = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 4).getValues();
    projects = pData.map((row, index) => ({
      id: index + 2, name: row[0], allocated: Number(row[1]) || 0, spent: Number(row[2]) || 0, balance: Number(row[3]) || 0
    }));
  }

  let expenses = [];
  if (eSheet.getLastRow() > 1) {
    const eData = eSheet.getRange(2, 1, eSheet.getLastRow() - 1, 8).getValues();
    expenses = eData.reverse().map(r => [
      r[0] instanceof Date ? r[0].toISOString() : r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7]
    ]);
  }

  let replenishments = [];
  if (rSheet.getLastRow() > 1) {
    const rData = rSheet.getRange(2, 1, rSheet.getLastRow() - 1, 9).getValues();
    replenishments = rData.reverse().map(r => [
      r[0] instanceof Date ? r[0].toISOString() : r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8] || ''
    ]);
  }

  let cashAdvances = [];
  if (cSheet.getLastRow() > 1) {
    const cData = cSheet.getRange(2, 1, cSheet.getLastRow() - 1, 8).getValues();
    cashAdvances = cData.reverse().map(r => [
      r[0] instanceof Date ? r[0].toISOString() : r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7] || ''
    ]);
  }

  let pendingChecks = [];
  let historyChecks = [];
  if (chkSheet && chkSheet.getLastRow() > 1) {
    const chkData = chkSheet.getDataRange().getValues();
    for (let i = chkData.length - 1; i >= 1; i--) {
      let row = chkData[i];
      if (!row[2] || !row[3]) continue; 
      
      let item = {
        rowIdx: i + 1,
        encodedBy: row[1] ? row[1].toString() : "Unknown",
        project: row[2] ? row[2].toString() : "",
        checkNo: row[3] ? row[3].toString() : "",
        amount: parseFloat(row[4]) || 0,
        dueDate: row[5] instanceof Date ? row[5].toISOString() : (row[5] ? row[5].toString() : ""),
        status: row[6] ? row[6].toString().trim() : "Pending",
        dateDeposited: row[7] instanceof Date ? row[7].toISOString() : (row[7] ? row[7].toString() : ""),
        depositedBy: row[8] ? row[8].toString() : ""
      };

      if (item.status === "Pending Deposit") pendingChecks.push(item);
      else historyChecks.push(item);
    }
  }
  
  return { projects, expenses, replenishments, cashAdvances, pendingChecks, historyChecks, userAllowedSites };
}

/* --- PETTY CASH & ADVANCE LOGIC --- */
function submitExpense(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    
    let totalAmount = 0;
    payload.items.forEach(i => totalAmount += Number(i.amount));
    
    if (totalAmount <= 0) throw new Error("Total expense amount must be greater than zero.");
    if (totalAmount > 5000) throw new Error("Combined transactions over ₱5,000 are not permitted in Petty Cash.");
    
    const pSheet = SS.getSheetByName('Projects');
    const projectRow = pSheet.getRange(payload.projectId, 1, 1, 4).getValues()[0];
    let currentBalance = Number(projectRow[3]) || 0;
    
    if (totalAmount > currentBalance) throw new Error("Insufficient petty cash balance for this project.");

    const timestamp = new Date();
    const dateStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "yyyyMMdd");
    const docRef = "PC-" + dateStr + "-" + Math.floor(1000 + Math.random() * 9000);

    let receiptUrl = "No Receipt";
    if (payload.fileData) {
      const blob = Utilities.newBlob(Utilities.base64Decode(payload.fileData.split(',')[1]), payload.mimeType);
      const ext = payload.fileName.split('.').pop();
      
      const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
      
      let userFolder;
      const uFolders = rootFolder.getFoldersByName(payload.user);
      if (uFolders.hasNext()) userFolder = uFolders.next();
      else userFolder = rootFolder.createFolder(payload.user);
      
      let targetFolder;
      const catFolders = userFolder.getFoldersByName("Petty Cash");
      if (catFolders.hasNext()) targetFolder = catFolders.next();
      else targetFolder = userFolder.createFolder("Petty Cash");

      let baseName = docRef;
      let finalName = baseName + "." + ext;
      let counter = 2;
      
      while (targetFolder.getFilesByName(finalName).hasNext()) {
        finalName = baseName + "_" + counter + "." + ext;
        counter++;
      }
      
      blob.setName(finalName);
      receiptUrl = targetFolder.createFile(blob).getUrl();
    }

    const eSheet = SS.getSheetByName('Expenses');
    let rowsToInsert = [];
    
    payload.items.forEach(item => {
       currentBalance -= Number(item.amount);
       rowsToInsert.push([timestamp, docRef, payload.user, payload.projectName, item.item, item.amount, currentBalance, receiptUrl]);
    });
    
    if (rowsToInsert.length > 0) {
       eSheet.getRange(eSheet.getLastRow() + 1, 1, rowsToInsert.length, rowsToInsert[0].length).setValues(rowsToInsert);
    }
    
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; } finally { lock.releaseLock(); }
}

function requestCashAdvance(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const cSheet = SS.getSheetByName('CashAdvances');
    const data = cSheet.getDataRange().getValues();
    const tz = Session.getScriptTimeZone();
    const todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

    let todayRequested = 0;
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === payload.user && data[i][6] !== 'Denied') {
        let reqDateStr = Utilities.formatDate(new Date(data[i][0]), tz, "yyyy-MM-dd");
        if (reqDateStr === todayStr) todayRequested += Number(data[i][4]);
      }
    }
    const availableLimit = Number(payload.dailySalary) - todayRequested;
    if (Number(payload.totalAmount) > availableLimit) throw new Error(`Amount exceeds your available daily limit of ₱${availableLimit.toLocaleString()}`);

    const timestamp = new Date();
    const reqId = "CA-" + timestamp.getTime().toString().slice(-6); 
    
    let rowsToInsert = [];

    payload.items.forEach(item => {
      // 0:Timestamp, 1:ReqID, 2:User, 3:Email, 4:Amount, 5:Reason, 6:Status, 7:Item Details
      rowsToInsert.push([timestamp, reqId, payload.user, payload.email, item.amount, payload.reason, 'Pending', item.name]);
    });

    if (rowsToInsert.length > 0) {
       cSheet.getRange(cSheet.getLastRow() + 1, 1, rowsToInsert.length, rowsToInsert[0].length).setValues(rowsToInsert);
    }

    notifyAccounting('Cash Advance', payload.user, payload.totalAmount);
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; } finally { lock.releaseLock(); }
}

function requestReplenishment(payload) {
  try {
    const amountStr = payload.amount.toString();
    
    if (/[^0-9.,]/.test(amountStr)) {
      throw new Error("Invalid characters detected. Only numbers, commas, and periods are allowed for the amount.");
    }
    
    const cleanAmount = Number(amountStr.replace(/,/g, ''));
    if (isNaN(cleanAmount) || cleanAmount <= 0) {
      throw new Error("Invalid amount entered. Value must be greater than zero.");
    }

    const rSheet = SS.getSheetByName('Replenishments');
    const reqId = "REP-" + new Date().getTime().toString().slice(-6);
    rSheet.appendRow([new Date(), reqId, payload.user, payload.email, payload.projectId, payload.projectName, cleanAmount, 'Pending', '']);
    notifyAccounting('Petty Cash Replenishment', payload.user, cleanAmount);
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; }
}

function directReplenish(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const amountStr = payload.amount.toString();
    if (/[^0-9.,]/.test(amountStr)) throw new Error("Invalid characters detected.");
    
    const cleanAmount = Number(amountStr.replace(/,/g, ''));
    if (isNaN(cleanAmount) || cleanAmount <= 0) throw new Error("Invalid amount entered.");

    const pSheet = SS.getSheetByName('Projects');
    const currentAlloc = Number(pSheet.getRange(payload.projectId, 2).getValue()) || 0;
    pSheet.getRange(payload.projectId, 2, 1, 1).setValue(currentAlloc + cleanAmount);

    const reqId = "DIR-" + new Date().getTime().toString().slice(-6);
    const reqAmount = cleanAmount.toLocaleString('en-US', {minimumFractionDigits: 2});
    
    let attachedFile = null;
    let fileUrl = "-";

    try {
      const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID); 
      let userFolder;
      const uFolders = rootFolder.getFoldersByName(payload.user);
      if (uFolders.hasNext()) userFolder = uFolders.next();
      else userFolder = rootFolder.createFolder(payload.user);

      let catFolder; 
      const catFolders = userFolder.getFoldersByName("Petty Cash");
      if (catFolders.hasNext()) catFolder = catFolders.next(); 
      else catFolder = userFolder.createFolder("Petty Cash");

      let baseName = reqId;
      let finalName = baseName + ".pdf";
      let counter = 2;
      while (catFolder.getFilesByName(finalName).hasNext()) {
        finalName = baseName + "_" + counter + ".pdf";
        counter++;
      }

      let html = `<div style="font-family: Arial, sans-serif; padding: 40px;"><h2>Direct Replenishment Confirmation</h2><p><strong>Document ID:</strong> ${reqId}</p><p><strong>Status:</strong> DIRECT LOG (APPROVED)</p><hr><p><strong>Amount:</strong> PHP ${reqAmount}</p><p><strong>Project Name:</strong> ${payload.projectName}</p><p><strong>Processed By:</strong> ${payload.user}</p></div>`;
      const blob = Utilities.newBlob(html, MimeType.HTML).getAs(MimeType.PDF).setName(finalName);
      
      attachedFile = catFolder.createFile(blob);
      fileUrl = attachedFile.getUrl();
    } catch (pdfErr) { console.error("PDF Generation failed"); }

    const rSheet = SS.getSheetByName('Replenishments');
    rSheet.appendRow([new Date(), reqId, payload.user, payload.email, payload.projectId, payload.projectName, cleanAmount, 'Approved', fileUrl]);
    
    notifyUser(payload.email, 'Direct Fund Replenishment', 'Logged & Approved', reqAmount, 'Project Name:', payload.projectName, attachedFile);
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; } finally { lock.releaseLock(); }
}

function processBatchReplenish(reqIds, action) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const rSheet = SS.getSheetByName('Replenishments');
    const pSheet = SS.getSheetByName('Projects');
    const data = rSheet.getDataRange().getValues();
    
    let rootFolder, categoryName;
    if (action === 'Approved') {
       rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
       categoryName = 'Petty Cash';
    }

    reqIds.forEach(reqId => {
      const rowIndex = data.findIndex(r => r[1] === reqId);
      if (rowIndex !== -1 && data[rowIndex][7] === 'Pending') {
        rSheet.getRange(rowIndex + 1, 8).setValue(action);
        
        const requestorName = data[rowIndex][2];
        const requestorEmail = data[rowIndex][3];
        const projectId = data[rowIndex][4];
        const rawAmount = Number(data[rowIndex][6]);
        const reqAmount = rawAmount.toLocaleString('en-US', {minimumFractionDigits: 2});
        const detailLabel = "Project Name:";
        const detailValue = data[rowIndex][5];
        
        let attachedFile = null;
        let fileUrl = "-";

        if (action === 'Approved') {
          const currentAlloc = Number(pSheet.getRange(projectId, 2).getValue()) || 0;
          pSheet.getRange(projectId, 2, 1, 1).setValue(currentAlloc + rawAmount);
          
          try {
            let userFolder;
            const uFolders = rootFolder.getFoldersByName(requestorName);
            if (uFolders.hasNext()) userFolder = uFolders.next();
            else userFolder = rootFolder.createFolder(requestorName);

            let catFolder; 
            const catFolders = userFolder.getFoldersByName(categoryName);
            if (catFolders.hasNext()) catFolder = catFolders.next(); 
            else catFolder = userFolder.createFolder(categoryName);

            let baseName = reqId;
            let finalName = baseName + ".pdf";
            let counter = 2;
            while (catFolder.getFilesByName(finalName).hasNext()) {
              finalName = baseName + "_" + counter + ".pdf";
              counter++;
            }

            let html = `<div style="font-family: Arial, sans-serif; padding: 40px;"><h2>Approved Replenishment</h2><p><strong>Document ID:</strong> ${reqId}</p><p><strong>Status:</strong> APPROVED</p><hr><p><strong>Amount:</strong> PHP ${reqAmount}</p><p><strong>${detailLabel}</strong> ${detailValue}</p></div>`;
            const blob = Utilities.newBlob(html, MimeType.HTML).getAs(MimeType.PDF).setName(finalName);
            
            attachedFile = catFolder.createFile(blob);
            fileUrl = attachedFile.getUrl();
          } catch (pdfErr) { console.error(pdfErr); }
        }
        
        rSheet.getRange(rowIndex + 1, 9).setValue(fileUrl);
        notifyUser(requestorEmail, 'Petty Cash Replenishment', action, reqAmount, detailLabel, detailValue, attachedFile);
      }
    });
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; } finally { lock.releaseLock(); }
}

function processBatchCA(reqIds, action) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const sheet = SS.getSheetByName('CashAdvances'); 
    const data = sheet.getDataRange().getValues();
    
    let updates = [];
    let reqTotals = {};

    for (let i = 1; i < data.length; i++) {
      const rId = data[i][1];
      if (reqIds.includes(rId) && data[i][6] === 'Pending') {
        updates.push({row: i + 1, col: 7, val: action});
        if (!reqTotals[rId]) reqTotals[rId] = { amount: 0, email: data[i][3], reason: data[i][5] };
        reqTotals[rId].amount += Number(data[i][4]);
      }
    }

    updates.forEach(u => sheet.getRange(u.row, u.col).setValue(u.val));

    for (let rId in reqTotals) {
      notifyUser(reqTotals[rId].email, 'Cash Advance', action, reqTotals[rId].amount.toLocaleString('en-US', {minimumFractionDigits: 2}), "Reason:", reqTotals[rId].reason, null);
    }
    
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; } finally { lock.releaseLock(); }
}

/* --- PDC CHECKS LOGIC --- */
function submitChecks(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SS.getSheetByName('Check Logs');
    const now = new Date();
    
    let rowsToInsert = [];
    payload.checks.forEach(c => {
      rowsToInsert.push([now, payload.user, payload.project, c.checkNo, c.amount, c.dueDate, "Pending Deposit", "", ""]);
    });
    
    if(rowsToInsert.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToInsert.length, rowsToInsert[0].length).setValues(rowsToInsert);
    }
    
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function markAsDeposited(payload) {
  try {
    const sheet = SS.getSheetByName('Check Logs');
    const now = new Date();
    payload.rowIndices.forEach(r => {
      sheet.getRange(r, 7, 1, 3).setValues([["Deposited", now, payload.user]]);
    });
    return { success: true };
  } catch(e) { return { success: false, error: e.toString() }; }
}

function notifySchedioDaily() {
  const checkSheet = SS.getSheetByName('Check Logs');
  const settingsSheet = SS.getSheetByName('Settings');
  
  if (!checkSheet || checkSheet.getLastRow() < 2) return;
  if (!settingsSheet || settingsSheet.getLastRow() < 2) return;

  const settingsData = settingsSheet.getDataRange().getValues();
  const emailRow = settingsData.find(row => row[0] === "Notification Email");
  
  if (!emailRow || !emailRow[1]) return; 
  
  const targetEmail = emailRow[1].toString().trim();

  const data = checkSheet.getDataRange().getValues();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  let checksToDepositToday = [];

  for (let i = 1; i < data.length; i++) {
    const dueDateVal = data[i][5];
    const status = data[i][6].toString().trim();
    if (status === "Pending Deposit" && dueDateVal instanceof Date) {
      const dueDate = new Date(dueDateVal); dueDate.setHours(0, 0, 0, 0);
      if (dueDate.getTime() <= today.getTime()) {
        checksToDepositToday.push({
          project: data[i][2], checkNo: data[i][3], amount: data[i][4], 
          dueDate: Utilities.formatDate(dueDate, Session.getScriptTimeZone(), "MMM dd, yyyy")
        });
      }
    }
  }

  if (checksToDepositToday.length > 0) {
    const subject = "ACTION REQUIRED: Checks Ready for Deposit Today";
    let body = "Hello,\n\nThe following Post-Dated Checks from the vault are due for deposit today:\n\n";
    checksToDepositToday.forEach(c => {
      body += `• Project: ${c.project} | Check No: ${c.checkNo} | Amount: ${c.amount.toLocaleString('en-US', {minimumFractionDigits: 2})} | Due: ${c.dueDate}\n`;
    });
    body += "\n\nPlease ensure these are deposited to the bank.\n\nRegards,\nPDC System";
    GmailApp.sendEmail(targetEmail, subject, body);
  }
}

/* --- EMAIL HELPERS --- */
function notifyAccounting(type, user, amount) {
   const url = ScriptApp.getService().getUrl();
   const users = SS.getSheetByName('Users').getDataRange().getValues();
   const emails = users.filter(r => r[4].toString().toLowerCase() === 'accounting').map(r => r[0]);
   const subject = `New ${type} Request - ${user}`;
   const body = `A new ${type} request for ₱${Number(amount).toLocaleString()} has been submitted by ${user}.\n\nPlease review it in the portal: ${url}`;
   if (emails.length > 0) GmailApp.sendEmail(emails.join(','), subject, body);
}

function notifyUser(email, type, status, reqAmount, detailLabel, detailValue, attachedFile) {
   const url = ScriptApp.getService().getUrl();
   const subject = `Update on your ${type} Request: ${status}`;
   let body = `Hello,\n\nYour recent ${type} request has been ${status}.\n\n--- Request Details ---\nAmount: PHP ${reqAmount}\n${detailLabel} ${detailValue}\n\nView portal details here: ${url}\n`;
   let options = {};
   if (attachedFile) { options.attachments = [attachedFile.getAs(MimeType.PDF)]; body += `\nPlease find the official approved document attached to this email.`; }
   if (email) GmailApp.sendEmail(email, subject, body, options);
}