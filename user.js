function loginUser(identifier, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = ss.getSheetByName('Users').getDataRange().getValues();
    const input = identifier.toString().trim().toLowerCase();
    
    const rowIndex = data.findIndex(row => 
      (row[0] && row[0].toString().trim().toLowerCase() === input) || 
      (row[1] && row[1].toString().trim().toLowerCase() === input)
    );

    if (rowIndex === -1) return { error: "User account not found." };

    const email = data[rowIndex][0];
    const fullName = data[rowIndex][1];
    const storedPass = data[rowIndex][2];
    const salt = data[rowIndex][3];
    const role = data[rowIndex][4] ? data[rowIndex][4].toString().toLowerCase() : "employee";
    const dailySalary = Number(data[rowIndex][5]) || 0;
    const allowedSites = data[rowIndex][6] ? data[rowIndex][6].toString() : "";
    
    const isNewUser = (!salt || salt.toString().trim() === "");

    if (isNewUser) {
      if (password.toString() === storedPass.toString()) {
        return { success: true, email, fullName, role, dailySalary, allowedSites, isNew: true };
      }
    } else {
      if (hashPassword(password, salt) === storedPass) {
        return { success: true, email, fullName, role, dailySalary, allowedSites, isNew: false };
      }
    }
    return { error: "Incorrect password." };
  } catch (e) { return { error: e.toString() }; }
}

function finalizePassword(name, newPassword) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const rowIndex = data.findIndex(r => r[1].toString().trim() === name.toString().trim());
  
  if (rowIndex === -1) return "User verification failed.";

  const salt = Utilities.getUuid(); 
  const hashedPassword = hashPassword(newPassword, salt);
  
  sheet.getRange(rowIndex + 1, 3, 1, 2).setValues([[hashedPassword, salt]]);
  SpreadsheetApp.flush();
  return "SUCCESS";
}

function hashPassword(password, salt) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + salt);
  return digest.map(byte => ('0' + (byte & 0xFF).toString(16)).slice(-2)).join('');
}

function resetPassword(identifier) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    const input = identifier.toString().trim().toLowerCase();

    const rowIndex = data.findIndex(row => 
      (row[0] && row[0].toString().trim().toLowerCase() === input) || 
      (row[1] && row[1].toString().trim().toLowerCase() === input)
    );

    if (rowIndex === -1) return { error: "User account not found." };

    const email = data[rowIndex][0];
    const fullName = data[rowIndex][1];

    // Generate a random 8-character temporary code
    const newCode = Math.random().toString(36).slice(-8).toUpperCase();

    // Set the new code as the password and clear the salt.
    // Clearing the salt ensures the system treats them as a new user when they log in, 
    // prompting the "Setup Password" modal right away.
    sheet.getRange(rowIndex + 1, 3, 1, 2).setValues([[newCode, ""]]);
    SpreadsheetApp.flush();

    // Send the email with the code
    const subject = "Password Reset Request - Finance Portal";
    const body = `Hello ${fullName},\n\nYour password reset request has been processed.\n\nYour temporary login code is: ${newCode}\n\nPlease log in using this code. You will be prompted to set up a new password immediately after.\n\nThank you.`;

    MailApp.sendEmail(email, subject, body);

    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}
