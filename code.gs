const UNIVERSITY_DOMAIN = "@stud.tiss.ac.in"; // Change to your university's domain (or set to "" to allow any email during testing)
const VAULT_FOLDER_NAME = "UniChat_Encrypted_Vault";

function doGet() {
  const userEmail = Session.getActiveUser().getEmail();
  if (UNIVERSITY_DOMAIN && userEmail && !userEmail.endsWith(UNIVERSITY_DOMAIN)) {
    return HtmlService.createHtmlOutput("<h3>Access Denied: University email required.</h3>");
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('UniChat - Encrypted Campus Messenger')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Get or create the private Google Drive folder for encrypted files & voice notes
function getVaultFolder() {
  const folders = DriveApp.getFoldersByName(VAULT_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(VAULT_FOLDER_NAME);
}

// Register public encryption key & fetch/create student profile
function registerPublicKey(email, publicKeyJwk) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    const defaultName = email.split('@')[0];
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === email) {
        sheet.getRange(i + 1, 2, 1, 2).setValues([[publicKeyJwk, new Date()]]);
        return {
          email: email,
          displayName: data[i][3] || defaultName,
          department: data[i][4] || "Student",
          avatarData: data[i][5] || ""
        };
      }
    }
    sheet.appendRow([email, publicKeyJwk, new Date(), defaultName, "Student", ""]);
    return { email: email, displayName: defaultName, department: "Student", avatarData: "" };
  } finally {
    lock.releaseLock();
  }
}

// Save updated student profile (Name, Department/Batch, Profile Picture)
function updateUserProfile(email, displayName, department, avatarData) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === email) {
        sheet.getRange(i + 1, 4, 1, 3).setValues([[displayName, department, avatarData]]);
        return "Saved";
      }
    }
    return "User not found";
  } finally {
    lock.releaseLock();
  }
}

// Fetch all registered students for the contact list
function getContacts(myEmail) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const contacts = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0] !== myEmail) {
      contacts.push({
        email: data[i][0],
        publicKey: data[i][1],
        displayName: data[i][3] || data[i][0].split('@')[0],
        department: data[i][4] || "Student",
        avatarData: data[i][5] || ""
      });
    }
  }
  return contacts;
}

// Send an encrypted text message
function sendEncryptedMessage(sender, recipient, encryptedBase64, ivBase64) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Messages');
    const msgId = Utilities.getUuid();
    sheet.appendRow([new Date(), sender, recipient, encryptedBase64, ivBase64, "text", "", msgId]);
    return msgId;
  } finally {
    lock.releaseLock();
  }
}

// Step 1 of Chunked File Upload: Create empty placeholder file in Drive
function initEncryptedUpload() {
  const folder = getVaultFolder();
  const file = folder.createFile("enc_" + Date.now() + ".bin", "", "text/plain");
  return file.getId();
}

// Step 2 of Chunked File Upload: Append Base64 chunks safely
function appendEncryptedChunk(fileId, chunkB64) {
  const file = DriveApp.getFileById(fileId);
  const existing = file.getBlob().getDataAsString();
  file.setContent(existing + chunkB64);
  return "OK";
}

// Step 3 of Chunked File Upload: Log the encrypted file message in Google Sheets
function finalizeEncryptedFile(sender, recipient, encryptedMetaB64, ivB64, fileId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Messages');
    const msgId = Utilities.getUuid();
    sheet.appendRow([new Date(), sender, recipient, encryptedMetaB64, ivB64, "file", fileId, msgId]);
    return msgId;
  } finally {
    lock.releaseLock();
  }
}

// Download encrypted Base64 data from Drive for browser decryption
function downloadEncryptedFile(fileId) {
  const file = DriveApp.getFileById(fileId);
  return file.getBlob().getDataAsString();
}

// Fetch 1-on-1 conversation thread
function fetchConversation(myEmail, peerEmail) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Messages');
  const data = sheet.getDataRange().getValues();
  const thread = [];
  
  for (let i = 1; i < data.length; i++) {
    const sender = data[i][1];
    const recipient = data[i][2];
    if ((sender === myEmail && recipient === peerEmail) || 
        (sender === peerEmail && recipient === myEmail)) {
      thread.push({
        timestamp: Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), "h:mm a"),
        sender: sender,
        ciphertext: data[i][3],
        iv: data[i][4],
        msgType: data[i][5] || "text",
        fileId: data[i][6] || "",
        msgId: data[i][7] || ("row_" + i)
      });
    }
  }
  return thread;
}

// Delete a sent message (and trash its encrypted Drive file if present)
function deleteMessage(msgId, requesterEmail) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Messages');
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][7] === msgId) {
        if (data[i][1] !== requesterEmail) {
          throw new Error("Unauthorized: You can only delete your own messages.");
        }
        const driveFileId = data[i][6];
        if (driveFileId) {
          try {
            DriveApp.getFileById(driveFileId).setTrashed(true);
          } catch (e) {}
        }
        sheet.deleteRow(i + 1);
        return "Deleted";
      }
    }
    return "Not found";
  } finally {
    lock.releaseLock();
  }
}
