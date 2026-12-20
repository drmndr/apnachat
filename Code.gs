const DB = () => SpreadsheetApp.getActiveSpreadsheet();

function jsonResult(data) {
  return JSON.stringify(data);
}

function hashPassword(password, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + password,
    Utilities.Charset.UTF_8
  );
  return Utilities.base64Encode(bytes);
}

function savePassword(password) {
  const salt = Utilities.getUuid();
  return salt + "$" + hashPassword(password, salt);
}

function verifyPassword(password, stored) {
  const parts = String(stored || "").split("$");
  if (parts.length !== 2) return false;
  return hashPassword(password, parts[0]) === parts[1];
}

// पहली बार Super Admin बनाने के लिए
function createInitialAdmin() {
  const props = PropertiesService.getScriptProperties();
  const username = props.getProperty("BOOTSTRAP_ADMIN_USERNAME");
  const password = props.getProperty("BOOTSTRAP_ADMIN_PASSWORD");

  if (!username || !password || password.length < 12) {
    throw new Error("Project Settings में Bootstrap username और कम से कम 12 अक्षर का password सेट करें।");
  }

  const sheet = DB().getSheetByName("Admins");
  if (sheet.getLastRow() > 1) {
    throw new Error("Admin पहले से मौजूद है।");
  }

  sheet.appendRow([
    Utilities.getUuid(),
    username,
    savePassword(password),
    "SUPER_ADMIN"
  ]);

  props.deleteProperty("BOOTSTRAP_ADMIN_USERNAME");
  props.deleteProperty("BOOTSTRAP_ADMIN_PASSWORD");

  return "Super Admin created successfully!";
}

function requireAdmin(token) {
  const session = CacheService.getScriptCache().get("session_" + token);
  if (!session) throw new Error("Session expired. Login again.");
  const admin = JSON.parse(session);
  if (admin.role !== "SUPER_ADMIN") throw new Error("Access denied");
  return admin;
}

function requireUser(token) {
  const value = CacheService.getScriptCache().get("user_session_" + token);
  if (!value) throw new Error("Session expired. Login again.");

  const session = JSON.parse(value);
  const rows = DB().getSheetByName("Users").getDataRange().getValues();
  const user = rows.slice(1).find(r => String(r[0]) === String(session.id));

  if (!user || user[4] !== "ACTIVE") {
    throw new Error("आपका Account Active नहीं है।");
  }

  return {
    id: String(user[0]),
    username: String(user[1]),
    displayName: String(user[3] || user[1])
  };
}

// Session Verify (पेज रिफ्रेश पर ऑटो-लॉगिन के लिए)
function validateSession(token) {
  if (!token) throw new Error("No token");
  try {
    const user = requireUser(token);
    return { valid: true, role: "USER", userId: user.id, username: user.username, displayName: user.displayName };
  } catch (e) {
    const admin = requireAdmin(token);
    return { valid: true, role: "SUPER_ADMIN", userId: admin.id, username: admin.username, displayName: admin.username };
  }
}

// Unified Login
function authLogin(username, password) {
  username = String(username || "").trim();
  password = String(password || "");

  if (!username || !password) {
    throw new Error("Username और Password जरूरी हैं।");
  }

  const ss = DB();
  const adminSheet = ss.getSheetByName("Admins");
  if (!adminSheet) throw new Error("Admins Sheet नहीं मिली।");

  const admins = adminSheet.getDataRange().getValues();
  const adminIndex = admins.findIndex(
    (r, i) => i > 0 && String(r[1]).trim().toLowerCase() === username.toLowerCase()
  );

  if (adminIndex > 0) {
    const admin = admins[adminIndex];
    if (!verifyPassword(password, String(admin[2]))) {
      throw new Error("गलत Username या Password");
    }

    const token = Utilities.getUuid() + Utilities.getUuid();
    CacheService.getScriptCache().put(
      "session_" + token,
      JSON.stringify({ id: admin[0], username: admin[1], role: "SUPER_ADMIN" }),
      21600
    );

    logAction(admin[0], "ADMIN_LOGIN");

    return {
      success: true,
      token: token,
      userId: String(admin[0]),
      username: String(admin[1]),
      displayName: String(admin[1]),
      role: "SUPER_ADMIN",
      mustChangePassword: false
    };
  }

  const userSheet = ss.getSheetByName("Users");
  if (!userSheet) throw new Error("Users Sheet नहीं मिली।");

  const users = userSheet.getDataRange().getValues();
  const index = users.findIndex(
    (r, i) => i > 0 && String(r[1]).trim().toLowerCase() === username.toLowerCase()
  );

  if (index < 1) throw new Error("गलत Username या Password");

  const user = users[index];
  if (String(user[4]) !== "ACTIVE" || !verifyPassword(password, String(user[2]))) {
    throw new Error("गलत Login या Account Blocked है।");
  }

  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put(
    "user_session_" + token,
    JSON.stringify({ id: user[0], username: user[1], role: "USER" }),
    21600
  );

  userSheet.getRange(index + 1, 7).setValue(new Date());

  const mustChangePassword = user[9] === true || String(user[9]).toUpperCase() === "TRUE";

  return {
    success: true,
    token: token,
    userId: String(user[0]),
    username: String(user[1]),
    displayName: String(user[3] || user[1]),
    role: "USER",
    mustChangePassword: mustChangePassword
  };
}

// =====================================
// SCHEMA HELPERS (Columns Setup)
// =====================================
function ensureMessageSchema() {
  const sh = DB().getSheetByName("Messages");
  if (!sh) throw new Error("Messages Sheet नहीं मिली।");

  const headers = [
    { col: 7, name: "messageType" },
    { col: 8, name: "mediaFileId" },
    { col: 9, name: "mediaName" },
    { col: 10, name: "mediaUrl" },
    { col: 11, name: "isDeleted" }
  ];

  if (sh.getMaxColumns() < 11) {
    sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
  }

  headers.forEach(h => {
    if (!sh.getRange(1, h.col).getValue()) {
      sh.getRange(1, h.col).setValue(h.name);
    }
  });
}

function ensureProfileColumns() {
  const sh = DB().getSheetByName("Users");
  if (sh.getMaxColumns() < 9) {
    sh.insertColumnsAfter(sh.getMaxColumns(), 9 - sh.getMaxColumns());
  }
  if (!sh.getRange("H1").getValue()) sh.getRange("H1").setValue("about");
  if (!sh.getRange("I1").getValue()) sh.getRange("I1").setValue("photoUrl");
}

function ensureTypingSheet() {
  const ss = DB();
  let sh = ss.getSheetByName("Typing");
  if (!sh) {
    sh = ss.insertSheet("Typing");
    sh.appendRow(["userId", "chatWith", "isTyping", "updatedAt"]);
    sh.setFrozenRows(1);
  }
}

// =====================================
// ADMIN FUNCTIONS
// =====================================
function getUserLimit() {
  const rows = DB().getSheetByName("Settings").getDataRange().getValues();
  const item = rows.find(r => r[0] === "USER_LIMIT");
  return Number(item ? item[1] : 20);
}

function setUserLimit(token, limit) {
  const admin = requireAdmin(token);
  limit = Number(limit);
  if (!Number.isInteger(limit) || limit < 1 || limit > 5000) {
    throw new Error("Limit 1 से 5000 के बीच होनी चाहिए।");
  }
  const users = DB().getSheetByName("Users").getDataRange().getValues().slice(1).filter(r => r[4] === "ACTIVE");
  if (limit < users.length) {
    throw new Error("मौजूदा Active Users से कम Limit नहीं रख सकते।");
  }
  const sheet = DB().getSheetByName("Settings");
  const rows = sheet.getDataRange().getValues();
  const index = rows.findIndex(r => r[0] === "USER_LIMIT");
  if (index < 0) sheet.appendRow(["USER_LIMIT", limit]);
  else sheet.getRange(index + 1, 2).setValue(limit);

  logAction(admin.id, "USER_LIMIT_CHANGED:" + limit);
  return limit;
}

function getUsers(token) {
  requireAdmin(token);
  const sheet = DB().getSheetByName("Users");
  if (!sheet) throw new Error("Users Sheet नहीं मिली।");
  return sheet.getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]),
    username: String(r[1]),
    displayName: String(r[3] || r[1]),
    status: String(r[4] || "ACTIVE"),
    createdAt: r[5] instanceof Date ? r[5].toISOString() : String(r[5] || "")
  }));
}

function createUser(token, username, password, displayName) {
  const admin = requireAdmin(token);
  username = String(username).trim();
  password = String(password);

  if (!/^[a-zA-Z0-9_]{3,30}$/.test(username)) {
    throw new Error("Username 3-30 अक्षरों का होना चाहिए।");
  }
  if (password.length < 12) {
    throw new Error("Password कम से कम 12 अक्षरों का रखें।");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = DB().getSheetByName("Users");
    const rows = sheet.getDataRange().getValues().slice(1);
    if (rows.some(r => String(r[1]).toLowerCase() === username.toLowerCase())) {
      throw new Error("यह Username पहले से मौजूद है।");
    }
    const active = rows.filter(r => r[4] === "ACTIVE").length;
    if (active >= getUserLimit()) {
      throw new Error("User Limit पूरी हो चुकी है।");
    }

    sheet.appendRow([
      Utilities.getUuid(),
      username,
      savePassword(password),
      String(displayName || username).trim(),
      "ACTIVE",
      new Date(),
      ""
    ]);
    logAction(admin.id, "USER_CREATED:" + username);
    return "User successfully created!";
  } finally {
    lock.releaseLock();
  }
}

function updateUserStatus(token, userId, status) {
  const admin = requireAdmin(token);
  if (!["ACTIVE", "BLOCKED"].includes(status)) throw new Error("Invalid status");
  const sheet = DB().getSheetByName("Users");
  const rows = sheet.getDataRange().getValues();
  const index = rows.findIndex((r, i) => i > 0 && r[0] === userId);
  if (index < 1) throw new Error("User नहीं मिला।");
  sheet.getRange(index + 1, 5).setValue(status);
  logAction(admin.id, "USER_STATUS:" + status);
  return "Status updated!";
}

function deleteUser(token, userId) {
  const admin = requireAdmin(token);
  const sheet = DB().getSheetByName("Users");
  const rows = sheet.getDataRange().getValues();
  const index = rows.findIndex((r, i) => i > 0 && r[0] === userId);
  if (index < 1) throw new Error("User नहीं मिला।");
  sheet.deleteRow(index + 1);
  logAction(admin.id, "USER_DELETED:" + userId);
  return "User deleted!";
}

function getAdminChatHistory(token) {
  requireAdmin(token);
  const sheet = DB().getSheetByName("Messages");
  if (!sheet) throw new Error("Messages Sheet नहीं मिली।");
  ensureMessageSchema();

  const rows = sheet.getDataRange().getValues();
  const userRows = DB().getSheetByName("Users").getDataRange().getValues();
  const names = new Map(userRows.slice(1).map(r => [String(r[0]), String(r[3]) + " (@" + String(r[1]) + ")"]));

  return rows.slice(1).filter(r => r[0]).slice(-200).map(r => {
    const isDel = r[10] === true || String(r[10]).toUpperCase() === "TRUE";
    const type = String(r[6] || "TEXT");
    let text = String(r[3] || "");
    if (type === "IMAGE") text = "[Photo: " + String(r[8] || "Image") + "]";
    if (type === "PDF") text = "[PDF: " + String(r[8] || "Document.pdf") + "]";
    if (type === "AUDIO") text = "[Voice Message]";
    if (isDel) text += " (Deleted by user)";

    return {
      sender: names.get(String(r[1])) || "Deleted User",
      receiver: names.get(String(r[2])) || "Deleted User",
      message: text,
      createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || "")
    };
  });
}

function adminClearAllChats(token) {
  requireAdmin(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = DB().getSheetByName("Messages");
    const rows = sheet.getDataRange().getValues();
    let deletedMessages = 0;
    let deletedFiles = 0;

    rows.slice(1).forEach(r => {
      if (["IMAGE", "PDF", "AUDIO"].includes(String(r[6])) && r[7]) {
        try {
          DriveApp.getFileById(String(r[7])).setTrashed(true);
          deletedFiles++;
        } catch (e) {}
      }
      if (r[0]) deletedMessages++;
    });

    if (sheet.getLastRow() > 1) {
      sheet.deleteRows(2, sheet.getLastRow() - 1);
    }
    logAction("SUPER_ADMIN", "ALL_CHAT_HISTORY_CLEARED:" + deletedMessages);
    return {
      success: true,
      message: "All Chats Cleared! Messages: " + deletedMessages + ", Media Files: " + deletedFiles
    };
  } finally {
    lock.releaseLock();
  }
}

function resetUserPassword(token, userId) {
  const admin = requireAdmin(token);
  const DEFAULT_PASSWORD = "User@12345";
  const sheet = DB().getSheetByName("Users");
  const rows = sheet.getDataRange().getValues();
  const index = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(userId));
  if (index < 1) throw new Error("User नहीं मिला।");

  if (sheet.getMaxColumns() < 10) {
    sheet.insertColumnAfter(sheet.getMaxColumns());
  }
  if (!sheet.getRange("J1").getValue()) {
    sheet.getRange("J1").setValue("mustChangePassword");
  }

  sheet.getRange(index + 1, 3).setValue(savePassword(DEFAULT_PASSWORD));
  sheet.getRange(index + 1, 10).setValue(true);
  logAction(admin.id, "PASSWORD_RESET:" + userId);

  return { success: true, message: "Password Reset Successful! Default Password: User@12345" };
}

function logAction(adminId, action) {
  DB().getSheetByName("AuditLogs").appendRow([Utilities.getUuid(), adminId, action, new Date()]);
}

function doGet(e) {
  
  
    if (e && e.parameter && e.parameter.mic === "1") {
    return HtmlService.createHtmlOutputFromFile("MicRecorder")
      .setTitle("ApnaChat Voice Recorder")
      .addMetaTag("viewport", "width=device-width, initial-scale=1");
  }
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("ApnaChat")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}



// =====================================
// CORE MESSAGING & PAGINATION
// =====================================

function sendMessage(token, receiverId, message) {
  const sender = requireUser(token);
  message = String(message || "").trim();

  if (!message || message.length > 2000) {
    throw new Error("Message 1 से 2000 अक्षरों का होना चाहिए।");
  }
  if (sender.id === receiverId) {
    throw new Error("खुद को Message नहीं भेज सकते।");
  }

  ensureMessageSchema();
  const users = DB().getSheetByName("Users").getDataRange().getValues();
  const receiver = users.slice(1).find(r => String(r[0]) === String(receiverId) && r[4] === "ACTIVE");
  if (!receiver) throw new Error("Receiver उपलब्ध नहीं है।");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = Utilities.getUuid();
    const now = new Date();
    DB().getSheetByName("Messages").appendRow([
      id,
      sender.id,
      receiverId,
      message,
      now,
      "SENT",
      "TEXT",
      "",
      "",
      "",
      false
    ]);
    return {
      success: true,
      messageObj: {
        messageId: id,
        senderId: sender.id,
        receiverId: receiverId,
        message: message,
        createdAt: now.toISOString(),
        status: "SENT",
        messageType: "TEXT",
        mediaFileId: "",
        mediaName: "",
        mediaUrl: "",
        isDeleted: false
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function getConversationPage(token, otherUserId, beforeTimestamp, limit) {
  const current = requireUser(token);
  ensureMessageSchema();
  limit = Math.min(Number(limit) || 40, 100);

  const sheet = DB().getSheetByName("Messages");
  const rows = sheet.getDataRange().getValues();

  const statuses = rows.slice(1).map(r => [r[5]]);
  let updated = false;

  rows.slice(1).forEach((r, i) => {
    if (
      String(r[1]) === String(otherUserId) &&
      String(r[2]) === String(current.id) &&
      String(r[5]) !== "READ"
    ) {
      statuses[i][0] = "READ";
      r[5] = "READ";
      updated = true;
    }
  });

  if (updated && statuses.length > 0) {
    sheet.getRange(2, 6, statuses.length, 1).setValues(statuses);
  }

  const cutoff = beforeTimestamp ? new Date(beforeTimestamp).getTime() : Infinity;

  const filtered = rows.slice(1)
    .filter(r => {
      const isPair =
        (String(r[1]) === String(current.id) && String(r[2]) === String(otherUserId)) ||
        (String(r[1]) === String(otherUserId) && String(r[2]) === String(current.id));
      if (!isPair) return false;
      const t = new Date(r[4]).getTime();
      return t < cutoff;
    })
    .sort((a, b) => new Date(a[4]).getTime() - new Date(b[4]).getTime());

  const hasMore = filtered.length > limit;
  const sliced = filtered.slice(-limit);

  return {
    hasMore: hasMore,
    messages: sliced.map(formatMessageRow)
  };
}

// =====================================
// SMART POLLING
// =====================================
function syncChatState(token, activeChatUserId, lastTimestamp) {
  const current = requireUser(token);
  ensureMessageSchema();
  ensureTypingSheet();

  const ss = DB();
  const now = new Date();
  const nowMs = now.getTime();

  const userSheet = ss.getSheetByName("Users");
  const userRows = userSheet.getDataRange().getValues();
  const myIndex = userRows.findIndex((r, i) => i > 0 && String(r[0]) === String(current.id));
  if (myIndex > 0) {
    userSheet.getRange(myIndex + 1, 7).setValue(now);
  }

  let presence = { online: false, lastSeen: null };
  if (activeChatUserId) {
    const otherUser = userRows.slice(1).find(r => String(r[0]) === String(activeChatUserId));
    if (otherUser && otherUser[6] instanceof Date) {
      presence.online = nowMs - otherUser[6].getTime() < 45000;
      presence.lastSeen = otherUser[6].toISOString();
    }
  }

  let isTyping = false;
  if (activeChatUserId) {
    const typingRows = ss.getSheetByName("Typing").getDataRange().getValues();
    const rec = typingRows.slice(1).find(
      r => String(r[0]) === String(activeChatUserId) && String(r[1]) === String(current.id)
    );
    if (rec && rec[3] instanceof Date) {
      isTyping = Boolean(rec[2]) && (nowMs - rec[3].getTime() < 7000);
    }
  }

  const msgSheet = ss.getSheetByName("Messages");
  const msgRows = msgSheet.getDataRange().getValues();
  const statuses = msgRows.slice(1).map(r => [r[5]]);
  let statusChanged = false;

  const sinceMs = lastTimestamp ? new Date(lastTimestamp).getTime() : 0;
  const newMessages = [];
  const statusUpdates = [];

  msgRows.slice(1).forEach((r, i) => {
    const senderId = String(r[1]);
    const receiverId = String(r[2]);
    const currentStatus = String(r[5]);

    if (receiverId === String(current.id) && currentStatus !== "READ") {
      if (activeChatUserId && senderId === String(activeChatUserId)) {
        statuses[i][0] = "READ";
        r[5] = "READ";
        statusChanged = true;
      } else if (currentStatus === "SENT") {
        statuses[i][0] = "DELIVERED";
        r[5] = "DELIVERED";
        statusChanged = true;
      }
    }

    if (activeChatUserId) {
      const isThisChat =
        (senderId === String(current.id) && receiverId === String(activeChatUserId)) ||
        (senderId === String(activeChatUserId) && receiverId === String(current.id));

      if (isThisChat) {
        const msgTime = new Date(r[4]).getTime();
        if (msgTime > sinceMs) {
          newMessages.push(formatMessageRow(r));
        } else {
          statusUpdates.push({
            messageId: String(r[0]),
            status: String(r[5]),
            isDeleted: r[10] === true || String(r[10]).toUpperCase() === "TRUE"
          });
        }
      }
    }
  });

  if (statusChanged && statuses.length > 0) {
    msgSheet.getRange(2, 6, statuses.length, 1).setValues(statuses);
  }

  newMessages.sort((a, b) => new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime());

  return {
    presence: presence,
    isTyping: isTyping,
    newMessages: newMessages,
    statusUpdates: statusUpdates
  };
}

function formatMessageRow(r) {
  const isDeleted = r[10] === true || String(r[10]).toUpperCase() === "TRUE";
  return {
    messageId: String(r[0]),
    senderId: String(r[1]),
    receiverId: String(r[2]),
    message: isDeleted ? "🚫 This message was deleted" : String(r[3]),
    createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4]),
    status: String(r[5]),
    messageType: isDeleted ? "TEXT" : String(r[6] || "TEXT"),
    mediaFileId: isDeleted ? "" : String(r[7] || ""),
    mediaName: isDeleted ? "" : String(r[8] || ""),
    mediaUrl: isDeleted ? "" : String(r[9] || ""),
    isDeleted: isDeleted
  };
}

function updateTyping(token, otherUserId, typing) {
  const current = requireUser(token);
  ensureTypingSheet();

  const sheet = DB().getSheetByName("Typing");
  const rows = sheet.getDataRange().getValues();
  const index = rows.findIndex(
    (r, i) => i > 0 && String(r[0]) === String(current.id) && String(r[1]) === String(otherUserId)
  );

  const record = [current.id, otherUserId, Boolean(typing), new Date()];
  if (index > 0) {
    sheet.getRange(index + 1, 1, 1, 4).setValues([record]);
  } else {
    sheet.appendRow(record);
  }
  return true;
}

// =====================================
// SOFT DELETE & CLEAR CHAT
// =====================================
function deleteSingleMessage(token, messageId) {
  const user = requireUser(token);
  messageId = String(messageId || "");
  if (!messageId) throw new Error("Message ID नहीं मिली।");

  ensureMessageSchema();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = DB().getSheetByName("Messages");
    const rows = sheet.getDataRange().getValues();
    const index = rows.findIndex((r, i) => i > 0 && String(r[0]) === messageId);

    if (index < 1) throw new Error("Message नहीं मिला।");
    const row = rows[index];

    if (String(row[1]) !== String(user.id)) {
      throw new Error("आप केवल अपने भेजे गए Message ही Delete कर सकते हैं।");
    }

    if (["IMAGE", "PDF", "AUDIO"].includes(String(row[6])) && row[7]) {
      try {
        DriveApp.getFileById(String(row[7])).setTrashed(true);
      } catch (e) {}
    }

    sheet.getRange(index + 1, 4).setValue("🚫 This message was deleted");
    sheet.getRange(index + 1, 11).setValue(true);

    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function clearBothSidesChat(token, otherUserId) {
  const user = requireUser(token);
  otherUserId = String(otherUserId || "");
  if (!otherUserId) throw new Error("User ID नहीं मिली।");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = DB().getSheetByName("Messages");
    const rows = sheet.getDataRange().getValues();

    for (let i = rows.length - 1; i >= 1; i--) {
      const r = rows[i];
      const isThisChat =
        (String(r[1]) === String(user.id) && String(r[2]) === otherUserId) ||
        (String(r[1]) === otherUserId && String(r[2]) === String(user.id));

      if (isThisChat) {
        if (["IMAGE", "PDF", "AUDIO"].includes(String(r[6])) && r[7]) {
          try {
            DriveApp.getFileById(String(r[7])).setTrashed(true);
          } catch (e) {}
        }
        sheet.deleteRow(i + 1);
      }
    }
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// =====================================
// MEDIA SHARING (IMAGE + PDF + VOICE AUDIO)
// =====================================
function getApnaChatMediaFolder() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty("APNACHAT_PHOTO_FOLDER");
  if (folderId) {
    try {
      return DriveApp.getFolderById(folderId);
    } catch (e) {
      props.deleteProperty("APNACHAT_PHOTO_FOLDER");
    }
  }
  const folder = DriveApp.createFolder("ApnaChat_Private_Media");
  props.setProperty("APNACHAT_PHOTO_FOLDER", folder.getId());
  return folder;
}

function sendMediaMessage(token, receiverId, dataUrl, fileName) {
  const sender = requireUser(token);
  ensureMessageSchema();

  receiverId = String(receiverId || "");
  dataUrl = String(dataUrl || "");
  fileName = String(fileName || "ApnaChat_File");

  if (!receiverId || receiverId === String(sender.id)) {
    throw new Error("Invalid Receiver.");
  }

  const users = DB().getSheetByName("Users").getDataRange().getValues();
  const receiver = users.slice(1).find(r => String(r[0]) === receiverId && r[4] === "ACTIVE");
  if (!receiver) throw new Error("Receiver उपलब्ध नहीं है।");

  // Supports JPEG, PNG, WebP, PDF, and Audio (WebM, OGG, MP4, MP3, WAV)
    // Supports JPEG, PNG, WebP, PDF, and ALL mobile/desktop Audio formats
  const match = dataUrl.match(/^data:(image\/(?:jpeg|png|webp)|application\/pdf|audio\/[a-zA-Z0-9.+-]+(?:;[^;]+)?);base64,([A-Za-z0-9+/=]+)$/);
  if (!match) {
    throw new Error("Unsupported File Format.");
  }

  const fullMime = match[1];
  const baseMime = fullMime.split(";")[0];
  const base64 = match[2];

  // अधिकतम 3 MB फ़ाइल
  if (base64.length > 4200000) {
    throw new Error("फ़ाइल बहुत बड़ी है। अधिकतम 3 MB की फ़ाइल चुनें।");
  }

  const bytes = Utilities.base64Decode(base64);
  let msgType = "IMAGE";
  if (baseMime === "application/pdf") msgType = "PDF";
  else if (baseMime.startsWith("audio/")) msgType = "AUDIO";

  const extMap = {
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/webp": ".webp",
    "application/pdf": ".pdf",
    "audio/webm": ".webm",
    "audio/ogg": ".ogg",
    "audio/mp4": ".m4a",
    "audio/mpeg": ".mp3",
    "audio/wav": ".wav"
  };

    if (!/\.(jpg|jpeg|png|webp|pdf|webm|ogg|m4a|mp3|wav|3gp|amr|aac)$/i.test(fileName)) {
    fileName += (extMap[baseMime] || (msgType === "AUDIO" ? ".m4a" : ".bin"));
  }


  const blob = Utilities.newBlob(bytes, baseMime, fileName);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  let file = null;
  try {
    const folder = getApnaChatMediaFolder();
    file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const driveUrl = file.getUrl();

    const messageId = Utilities.getUuid();
    const now = new Date();
    let displayLabel = "[Photo]";
    if (msgType === "PDF") displayLabel = "[PDF: " + fileName + "]";
    else if (msgType === "AUDIO") displayLabel = "[Voice Message]";

    DB().getSheetByName("Messages").appendRow([
      messageId,
      sender.id,
      receiverId,
      displayLabel,
      now,
      "SENT",
      msgType,
      file.getId(),
      file.getName(),
      driveUrl,
      false
    ]);

    return {
      success: true,
      messageObj: {
        messageId: messageId,
        senderId: sender.id,
        receiverId: receiverId,
        message: displayLabel,
        createdAt: now.toISOString(),
        status: "SENT",
        messageType: msgType,
        mediaFileId: file.getId(),
        mediaName: file.getName(),
        mediaUrl: driveUrl,
        isDeleted: false
      }
    };
  } catch (e) {
    if (file) {
      try { file.setTrashed(true); } catch (ignored) {}
    }
    throw new Error("File Send Error: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

function getChatMedia(token, fileId) {
  let user = null;
  let isAdmin = false;
  try {
    user = requireUser(token);
  } catch (e) {
    requireAdmin(token);
    isAdmin = true;
  }

  fileId = String(fileId || "");
  if (!fileId) throw new Error("File ID नहीं मिली।");

  const rows = DB().getSheetByName("Messages").getDataRange().getValues();
  const allowed = rows.slice(1).some(r =>
    String(r[7]) === fileId &&
    ["IMAGE", "PDF", "AUDIO"].includes(String(r[6])) &&
    (isAdmin || String(r[1]) === String(user.id) || String(r[2]) === String(user.id))
  );

  if (!allowed) throw new Error("आपको इस फ़ाइल को देखने की अनुमति नहीं है।");

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mimeType = blob.getContentType();
  const bytes = blob.getBytes();

  return {
    name: file.getName(),
    mimeType: mimeType,
    dataUrl: "data:" + mimeType + ";base64," + Utilities.base64Encode(bytes)
  };
}

// =====================================
// PROFILE, CONTACTS & SEARCH
// =====================================
function getMyProfile(token) {
  const user = requireUser(token);
  ensureProfileColumns();
  const rows = DB().getSheetByName("Users").getDataRange().getValues();
  const r = rows.slice(1).find(x => String(x[0]) === String(user.id));
  if (!r) throw new Error("Profile नहीं मिला।");

  return {
    userId: String(r[0]),
    username: String(r[1]),
    displayName: String(r[3]),
    about: String(r[7] || ""),
    photoUrl: String(r[8] || "")
  };
}

function updateMyProfile(token, displayName, about, photoData) {
  const user = requireUser(token);
  ensureProfileColumns();

  displayName = String(displayName || "").trim();
  about = String(about || "").trim();
  photoData = String(photoData || "");

  if (!displayName || displayName.length > 50) {
    throw new Error("Display Name 1 से 50 अक्षरों का होना चाहिए।");
  }
  if (about.length > 150) {
    throw new Error("About अधिकतम 150 अक्षरों का हो सकता है।");
  }

  const sh = DB().getSheetByName("Users");
  const rows = sh.getDataRange().getValues();
  const index = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(user.id));
  if (index < 1) throw new Error("User नहीं मिला।");

  let photoUrl = String(rows[index][8] || "");
  if (photoData) {
    if (!/^data:image\/jpeg;base64,[A-Za-z0-9+/=]+$/.test(photoData)) {
      throw new Error("Invalid Profile Photo Format.");
    }
    if (photoData.length > 45000) {
      throw new Error("फोटो अभी भी बड़ी है। छोटी फोटो चुनें।");
    }
    photoUrl = photoData;
  }

  sh.getRange(index + 1, 4).setValue(displayName);
  sh.getRange(index + 1, 8).setValue(about);
  sh.getRange(index + 1, 9).setValue(photoUrl);

  return { success: true, displayName: displayName, about: about, photoUrl: photoUrl };
}

function getChatUsers(token) {
  const current = requireUser(token);
  ensureProfileColumns();

  const users = DB().getSheetByName("Users").getDataRange().getValues();
  const messages = DB().getSheetByName("Messages").getDataRange().getValues();
  const now = Date.now();

  return users.slice(1)
    .filter(r => String(r[0]) !== String(current.id) && r[4] === "ACTIVE")
    .map(r => {
      const lastSeen = r[6];
      const online = lastSeen instanceof Date && now - lastSeen.getTime() < 45000;

      const unreadCount = messages.slice(1).filter(m =>
        String(m[1]) === String(r[0]) &&
        String(m[2]) === String(current.id) &&
        String(m[5]) !== "READ" &&
        m[10] !== true
      ).length;

      return {
        id: String(r[0]),
        username: String(r[1]),
        displayName: String(r[3]),
        online: online,
        lastSeen: lastSeen instanceof Date ? lastSeen.toISOString() : null,
        about: String(r[7] || ""),
        photoUrl: String(r[8] || ""),
        unreadCount: unreadCount
      };
    });
}

function searchChatMessages(token, otherUserId, query) {
  const current = requireUser(token);
  query = String(query || "").trim().toLowerCase();
  if (query.length < 2) throw new Error("कम से कम 2 अक्षर लिखें।");

  const rows = DB().getSheetByName("Messages").getDataRange().getValues();
  return rows.slice(1)
    .filter(r => {
      const isDel = r[10] === true || String(r[10]).toUpperCase() === "TRUE";
      if (isDel) return false;
      const conversation =
        (String(r[1]) === String(current.id) && String(r[2]) === String(otherUserId)) ||
        (String(r[1]) === String(otherUserId) && String(r[2]) === String(current.id));
      return conversation && String(r[3]).toLowerCase().includes(query);
    })
    .slice(-500)
    .reverse()
    .slice(0, 50)
    .map(r => ({
      messageId: String(r[0]),
      senderId: String(r[1]),
      message: String(r[3]),
      createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4])
    }));
}

function updateMyPassword(token, oldPassword, newPassword) {
  token = String(token || "").trim();
  oldPassword = String(oldPassword || "");
  newPassword = String(newPassword || "");

  if (!token) throw new Error("Session नहीं मिली। दोबारा Login करें।");
  if (!oldPassword || !newPassword) throw new Error("दोनों Password भरना जरूरी है।");
  if (newPassword.length < 12) throw new Error("नया Password कम से कम 12 अक्षरों का होना चाहिए।");
  if (oldPassword === newPassword) throw new Error("नया Password पुराने Password से अलग रखें।");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let isAdmin = false;
    let account = null;
    try {
      account = requireUser(token);
    } catch (e) {
      account = requireAdmin(token);
      isAdmin = true;
    }

    const sheetName = isAdmin ? "Admins" : "Users";
    const sheet = DB().getSheetByName(sheetName);
    const rows = sheet.getDataRange().getValues();
    const index = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(account.id));
    if (index < 1) throw new Error("Account नहीं मिला।");

    const row = rows[index];
    if (!verifyPassword(oldPassword, String(row[2] || ""))) {
      throw new Error("Current Password गलत है।");
    }

    sheet.getRange(index + 1, 3).setValue(savePassword(newPassword));
    if (isAdmin) {
      logAction(account.id, "ADMIN_PASSWORD_CHANGED");
    } else {
      if (sheet.getMaxColumns() < 10) sheet.insertColumnsAfter(sheet.getMaxColumns(), 10 - sheet.getMaxColumns());
      sheet.getRange(index + 1, 10).setValue(false);
    }
    SpreadsheetApp.flush();
    return { success: true, message: "Password Successfully Updated!" };
  } finally {
    lock.releaseLock();
  }
}
