
// Chat-E backend — Google Apps Script

var ss = SpreadsheetApp.getActiveSpreadsheet();

function withScriptLock(fn) {
  // Internal helper: it must be called with a callback by another backend function.
  // This guard prevents "TypeError: fn is not a function" if it is run directly.
  if (typeof fn !== "function") {
    return { status: "error", message: "withScriptLock is an internal helper. Run runEchatBackendSetup instead." };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { status: "error", message: "Server busy. Please try again in a moment." };
  }
  try {
    return fn();
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function dispatchChatRpc_(data) {
  var allowed = {
    addGroupMember: addGroupMember,
    beginAuthenticatorSetup: beginAuthenticatorSetup,
    confirmAuthenticatorSetup: confirmAuthenticatorSetup,
    disableAuthenticator: disableAuthenticator,
    getAuthenticatorStatus: getAuthenticatorStatus,
    setMfaMethod: setMfaMethod,
    getWallpaper: getWallpaper,
    setWallpaper: setWallpaper,
    verifyLoginAuthenticator: verifyLoginAuthenticator,
    addUser: addUser,
    checkCalls: checkCalls,
    completePasswordReset: completePasswordReset,
    createGroup: createGroup,
    deleteMessage: deleteMessage,
    editMessage: editMessage,
    exportTranscript: exportTranscript,
    forgotPassword: forgotPassword,
    getAdminDashboard: getAdminDashboard,
    getCallHistory: getCallHistory,
    getConversation: getConversation,
    getGroupConversation: getGroupConversation,
    getGroupMembers: getGroupMembers,
    getGroupsForUser: getGroupsForUser,
    getRegisteredUsers: getRegisteredUsers,
    getRtcConfig: getRtcConfig,
    getStarredMessages: getStarredMessages,
    getTyping: getTyping,
    heartbeat: heartbeat,
    loginUser: loginUser,
    logoutUser: logoutUser,
    markMessagesAsRead: markMessagesAsRead,
    reactMessage: reactMessage,
    registerUser: registerUser,
    removeGroupMember: removeGroupMember,
    reportUser: reportUser,
    sendGroupMessage: sendGroupMessage,
    sendMessage: sendMessage,
    setTheme: setTheme,
    setTyping: setTyping,
    signalCall: signalCall,
    toggleBlock: toggleBlock,
    togglePin: togglePin,
    togglePinMessage: togglePinMessage,
    toggleStarMessage: toggleStarMessage,
    updateProfile: updateProfile,
    uploadChatFile: uploadChatFile,
    uploadVoiceNote: uploadVoiceNote,
    verifyLoginOtp: verifyLoginOtp,
    votePoll: votePoll,
  };
  var functionName = String(data.functionName || "");
  var fn = allowed[functionName];
  if (typeof fn !== "function") {
    return { status: "error", message: "Unsupported backend operation: " + functionName };
  }
  var args = Array.isArray(data.args) ? data.args : [];
  if (args.length > 12) {
    return { status: "error", message: "Too many arguments." };
  }
  return fn.apply(null, args);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: "error", message: "No event data received." });
    }

    var data = JSON.parse(e.postData.contents);
    var action = data.action;
    if (action === "chatRpc") return jsonResponse(dispatchChatRpc_(data));

    if (action === "register") return jsonResponse(registerUser(data));
    if (action === "getGoogleSignInConfig") return jsonResponse(getGoogleSignInConfig());
    if (action === "loginWithGoogle") return jsonResponse(loginWithGoogle(data));
    if (action === "login") return jsonResponse(loginUser(data));
    if (action === "verifyLoginOtp") return jsonResponse(verifyLoginOtp(data));
    if (action === "verifyLoginAuthenticator") return jsonResponse(verifyLoginAuthenticator(data));
    if (action === "beginAuthenticatorSetup") return jsonResponse(beginAuthenticatorSetup(data));
    if (action === "confirmAuthenticatorSetup") return jsonResponse(confirmAuthenticatorSetup(data));
    if (action === "disableAuthenticator") return jsonResponse(disableAuthenticator(data));
    if (action === "getAuthenticatorStatus") return jsonResponse(getAuthenticatorStatus(data));
    if (action === "setMfaMethod") return jsonResponse(setMfaMethod(data));
    if (action === "setWallpaper") return jsonResponse(setWallpaper(data));
    if (action === "getWallpaper") return jsonResponse(getWallpaper(data));
    if (action === "logout") return jsonResponse(logoutUser(data));
    if (action === "forgotPassword") return jsonResponse(forgotPassword(data));
    if (action === "completePasswordReset") return jsonResponse(completePasswordReset(data));
    if (action === "sendMessage") return jsonResponse(sendMessage(data));
    if (action === "addUser") return jsonResponse(addUser(data));
    if (action === "setNickname") return jsonResponse(setContactNickname(data));
    if (action === "markRead") return jsonResponse(markMessagesAsRead(data));
    if (action === "setTheme") return jsonResponse(setTheme(data));
    if (action === "togglePin") return jsonResponse(togglePin(data));
    if (action === "toggleBlock") return jsonResponse(toggleBlock(data));
    if (action === "editMessage") return jsonResponse(editMessage(data));
    if (action === "deleteMessage") return jsonResponse(deleteMessage(data));
    if (action === "reactMessage") return jsonResponse(reactMessage(data));
    if (action === "togglePinMessage") return jsonResponse(togglePinMessage(data));
    if (action === "toggleStarMessage") return jsonResponse(toggleStarMessage(data));
    if (action === "setTyping") return jsonResponse(setTypingStatus(data));
    if (action === "votePoll") return jsonResponse(votePoll(data));
    if (action === "signalCall") return jsonResponse(signalCall(data));
    if (action === "getRtcConfig") return jsonResponse(getRtcConfig(data.sessionToken));
    if (action === "uploadVoiceNote") return jsonResponse(uploadVoiceNote(data));
    if (action === "uploadChatFile") return jsonResponse(uploadChatFile(data));
    if (action === "createGroup") return jsonResponse(createGroup(data));
    if (action === "addGroupMember") return jsonResponse(addGroupMember(data));
    if (action === "removeGroupMember") return jsonResponse(removeGroupMember(data));
    if (action === "sendGroupMessage") return jsonResponse(sendGroupMessage(data));
    if (action === "reportUser") return jsonResponse(reportUser(data));
    if (action === "updateProfile") return jsonResponse(updateProfile(data));
    if (action === "getAdminDashboard") return jsonResponse(getAdminDashboard(data.sessionToken));

    return jsonResponse({ status: "error", message: "Invalid action: " + action });
  } catch (err) {
    return jsonResponse({ status: "error", message: "Server error: " + err.message });
  }
}

function doGet(e) {
  try {
    if (!e || !e.parameter || !e.parameter.action) {
      return HtmlService.createTemplateFromFile('Index')
        .evaluate()
        .setTitle('Chat-E')
        .setSandboxMode(HtmlService.SandboxMode.IFRAME)
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    var action = e.parameter.action;
    var token = e.parameter.sessionToken || "";
    if (action === "getUsers") return jsonResponse(getRegisteredUsers(token));
    if (action === "getConversation") return jsonResponse(getConversation(token, e.parameter.userB, e.parameter.lastSync, e.parameter.limit, e.parameter.beforeTimestamp));
    if (action === "getTyping") return jsonResponse(getTypingStatus(token, e.parameter.partnerEmail));
    if (action === "exportChat") return jsonResponse(exportChatTranscript(token, e.parameter.userB, e.parameter.isGroup === "true"));
    if (action === "checkCalls") return jsonResponse(checkIncomingCalls(token));
    if (action === "getGroups") return jsonResponse(getGroupsForUser(token));
    if (action === "getGroupMembers") return jsonResponse(getGroupMembers(token, e.parameter.groupId));
    if (action === "getGroupConversation") return jsonResponse(getGroupConversation(token, e.parameter.groupId, e.parameter.lastSync, e.parameter.limit, e.parameter.beforeTimestamp));
    if (action === "getCallHistory") return jsonResponse(getCallHistory(token));
    if (action === "getStarredMessages") return jsonResponse(getStarredMessages(token));

    return jsonResponse({ status: "error", message: "Invalid endpoint" });
  } catch (err) {
    return jsonResponse({ status: "error", message: "Server error: " + err.message });
  }
}

function getOrCreateSheet(sheetName) {
  if (!ss) {
    throw new Error("No active Google spreadsheet is connected to this Apps Script project.");
  }

  var headers = {
    Users: ["Email", "DisplayName", "Password", "Theme", "AvatarUrl", "Bio", "CreatedAt", "LastActive", "PasswordSalt", "Role", "TwoFactorEnabled", "AuthenticatorSecret", "AuthenticatorPendingSecret", "AuthenticatorPendingExpiresAt", "Wallpaper", "WallpaperFileId", "MfaMethod"],
    Contacts: ["OwnerEmail", "ContactEmail", "Nickname", "IsPinned", "IsBlocked", "Folder", "UpdatedAt"],
    Messages: ["MessageId", "SenderEmail", "RecipientEmail", "Text", "MediaUrl", "PollData", "ScheduledFor", "Timestamp", "IsRead", "IsEdited", "IsDeleted", "Reaction", "ExpiresAt", "ReplyTo", "ForwardedFrom", "IsPinned"],
    Typing: ["UserEmail", "ChatPartnerEmail", "IsTyping", "LastUpdated"],
    Calls: ["CallId", "CallerEmail", "RecipientEmail", "CallType", "OfferSignal", "AnswerSignal", "Status", "Timestamp", "OfferCandidates", "AnswerCandidates"],
    Groups: ["GroupId", "Name", "Description", "CreatedBy", "CreatedAt"],
    GroupMembers: ["GroupId", "MemberEmail", "Role", "JoinedAt"],
    GroupMessages: ["MessageId", "GroupId", "SenderEmail", "Text", "MediaUrl", "Timestamp", "ReplyTo", "Reaction", "IsDeleted", "IsEdited", "IsPinned"],
    StarredMessages: ["UserEmail", "MessageId", "ChatTarget", "IsGroup", "TextSnippet", "Timestamp"],
    Reports: ["ReportId", "ReporterEmail", "ReportedEmail", "Reason", "Details", "Status", "CreatedAt"],
    OTP: ["Email", "CodeHash", "Purpose", "ExpiresAt", "CreatedAt"],
    CallHistory: ["CallId", "CallerEmail", "RecipientEmail", "CallType", "StartedAt", "EndedAt", "Status"],
    Sessions: ["Token", "Email", "ExpiresAt", "CreatedAt"]
  };

  if (!headers[sheetName]) {
    throw new Error("Unknown Echat sheet: " + sheetName);
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers[sheetName]);

    if (sheetName === "Users") {
      sheet.appendRow([
        "aria@echat.ai",
        "Aria AI 🤖",
        "ai_secure_pass",
        "emerald",
        "https://images.unsplash.com/photo-1534528741775-53994a69daeb?w=100",
        "Always here to chat & test Echat!",
        new Date().toISOString(),
        new Date().toISOString()
      ]);
    }
  }

  var expected = headers[sheetName];
  var currentLastCol = Math.max(sheet.getLastColumn(), 1);
  var currentHeaders = sheet.getRange(1, 1, 1, currentLastCol).getValues()[0];
  expected.forEach(function(header) {
    if (currentHeaders.indexOf(header) === -1) {
      currentLastCol++;
      sheet.getRange(1, currentLastCol).setValue(header);
      currentHeaders.push(header);
    }
  });
  return sheet;
}

// User columns are looked up by header so existing spreadsheets remain compatible
// when new preference/security fields are appended to the Users sheet.
function userColumn_(sheet, headerName) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var index = headers.indexOf(headerName);
  if (index < 0) throw new Error("Missing Users column: " + headerName);
  return index + 1;
}

function findUserRow_(sheet, email) {
  email = String(email || "").trim().toLowerCase();
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim().toLowerCase() === email) return i + 1;
  }
  return -1;
}

function getUserField_(sheet, rowNumber, headerName) {
  return sheet.getRange(rowNumber, userColumn_(sheet, headerName)).getValue();
}

function setUserField_(sheet, rowNumber, headerName, value) {
  sheet.getRange(rowNumber, userColumn_(sheet, headerName)).setValue(value);
}

function truthySheetValue_(value) {
  return value === true || String(value).toUpperCase() === "TRUE" || String(value) === "1";
}

function createSession(email) {
  email = String(email || "").trim().toLowerCase();
  var token = Utilities.getUuid();
  var expiresAt = Date.now() + 7 * 24 * 60 * 60 * 1000;
  var cache = CacheService.getScriptCache();
  cache.put("sess_" + token, email, 21600);
  var sheet = getOrCreateSheet("Sessions");
  sheet.appendRow([token, email, expiresAt, new Date().toISOString()]);
  return token;
}

function requireSessionEmail(token) {
  token = String(token || "").trim();
  if (!token) throw new Error("Session expired. Please sign in again.");
  var cache = CacheService.getScriptCache();
  var cachedEmail = cache.get("sess_" + token);
  if (cachedEmail) return cachedEmail;

  var sheet = getOrCreateSheet("Sessions");
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === token) {
      if (Number(rows[i][2]) < Date.now()) {
        sheet.deleteRow(i + 1);
        throw new Error("Session expired. Please sign in again.");
      }
      var email = String(rows[i][1]).trim().toLowerCase();
      cache.put("sess_" + token, email, 21600);
      return email;
    }
  }
  throw new Error("Invalid session. Please sign in again.");
}

function validateSession(sessionToken) {
  try {
    var email = requireSessionEmail(sessionToken);
    var rows = getOrCreateSheet("Users").getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase() === email) {
        var isAdmin = getAdminEmails().indexOf(email) >= 0;
        return {
          status: "success",
          user: {
            email: email,
            displayName: rows[i][1],
            theme: rows[i][3] || "emerald",
            avatarUrl: rows[i][4] || "",
            bio: rows[i][5] || "Available",
            role: isAdmin ? "ADMIN" : "USER"
          }
        };
      }
    }
  } catch (e) {}
  return { status: "error", message: "Session expired." };
}

function logoutUser(data) {
  return withScriptLock(function() {
    var token = String((data && data.sessionToken) || "").trim();
    if (!token) return { status: "success" };
    CacheService.getScriptCache().remove("sess_" + token);
    var sheet = getOrCreateSheet("Sessions");
    var rows = sheet.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][0] === token) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
    return { status: "success" };
  });
}

function getConversationCacheKey(userA, userB) {
  var pair = [String(userA).toLowerCase(), String(userB).toLowerCase()].sort();
  return "conv_ts_" + pair[0] + "_" + pair[1];
}

function bumpConversationTimestamp(userA, userB) {
  var ts = String(Date.now());
  CacheService.getScriptCache().put(getConversationCacheKey(userA, userB), ts, 21600);
  return ts;
}

function bumpGroupTimestamp(groupId) {
  var ts = String(Date.now());
  CacheService.getScriptCache().put("grp_ts_" + groupId, ts, 21600);
  return ts;
}

function getAdminEmails() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty("ECHAT_ADMIN_EMAILS") || props.getProperty("ECHat_ADMIN_EMAILS") || "";
  return raw.toLowerCase().split(",").map(function(x) { return x.trim(); }).filter(Boolean);
}

function hashPassword(password, salt) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(password), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function saveOtp(email, code, purpose) {
  var sheet = getOrCreateSheet("OTP");
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase() === email && rows[i][2] === purpose) sheet.deleteRow(i + 1);
  }
  var salt = Utilities.getUuid();
  sheet.appendRow([email, hashPassword(code, salt), purpose, Date.now() + 10 * 60 * 1000, salt]);
}

function verifyOtpRecord(email, code, purpose) {
  var sheet = getOrCreateSheet("OTP");
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase() === email && rows[i][2] === purpose) {
      if (Number(rows[i][3]) < Date.now()) { sheet.deleteRow(i + 1); return false; }
      var valid = rows[i][1] === hashPassword(code, rows[i][4]);
      if (valid) sheet.deleteRow(i + 1);
      return valid;
    }
  }
  return false;
}

function sendOtpEmail(email, code, purpose) {
  MailApp.sendEmail({
    to: email,
    subject: purpose === "LOGIN" ? "Your Chat-E sign-in code" : "Your Echat Pro password reset code",
    body: "Your Echat Pro verification code is " + code + ". It expires in 10 minutes. If you did not request this, ignore this email."
  });
}


/**
 * Returns the public OAuth client ID used by Google Identity Services.
 * Configure Script Property CHAT_E_GOOGLE_CLIENT_ID in Project Settings.
 */
function getGoogleSignInConfig() {
  var clientId = PropertiesService.getScriptProperties().getProperty("CHAT_E_GOOGLE_CLIENT_ID");
  if (!clientId) {
    return { status: "not_configured", clientId: "" };
  }
  return { status: "success", clientId: clientId };
}

/**
 * Verifies a Google Identity Services ID token with Google's tokeninfo endpoint.
 * The OAuth client ID is checked server-side; never trust email/name from the browser.
 */
function verifyGoogleIdToken_(credential) {
  credential = String(credential || "").trim();
  if (!credential || credential.length > 10000) {
    throw new Error("Google sign-in did not provide a valid credential.");
  }

  var clientId = PropertiesService.getScriptProperties().getProperty("CHAT_E_GOOGLE_CLIENT_ID");
  if (!clientId) {
    throw new Error("Google sign-in has not been configured. Add CHAT_E_GOOGLE_CLIENT_ID in Apps Script Project Settings.");
  }

  var response = UrlFetchApp.fetch(
    "https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(credential),
    { method: "get", muteHttpExceptions: true }
  );
  if (response.getResponseCode() !== 200) {
    throw new Error("Google could not verify this sign-in. Please try again.");
  }

  var claims = JSON.parse(response.getContentText() || "{}");
  var issuer = String(claims.iss || "");
  var verified = String(claims.email_verified || "").toLowerCase() === "true";
  var expiresAt = Number(claims.exp || 0);

  if (claims.aud !== clientId) throw new Error("This Google sign-in is for a different application.");
  if (issuer !== "accounts.google.com" && issuer !== "https://accounts.google.com") {
    throw new Error("Google returned an untrusted token issuer.");
  }
  if (!verified || !claims.email) throw new Error("Your Google email address must be verified.");
  if (!expiresAt || expiresAt <= Math.floor(Date.now() / 1000)) {
    throw new Error("Your Google sign-in has expired. Please try again.");
  }
  if (!claims.sub) throw new Error("Google account identity is missing.");

  return {
    email: String(claims.email).trim().toLowerCase(),
    displayName: String(claims.name || claims.given_name || claims.email.split("@")[0]).trim().slice(0, 80),
    picture: String(claims.picture || "").trim().slice(0, 2000),
    subject: String(claims.sub)
  };
}

/**
 * Signs in an existing Chat-E account or creates one for a verified Google identity.
 * Existing custom profile pictures and profile names are preserved.
 */
function loginWithGoogle(data) {
  return withScriptLock(function() {
    var identity = verifyGoogleIdToken_(data && data.credential);
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, identity.email);
    var now = new Date().toISOString();
    var isAdmin = getAdminEmails().indexOf(identity.email) >= 0;

    if (row < 0) {
      var salt = Utilities.getUuid();
      var randomPassword = Utilities.getUuid() + Utilities.getUuid();
      sheet.appendRow([
        identity.email, identity.displayName,
        hashPassword(randomPassword, salt), "emerald", identity.picture,
        "Available", now, now, salt, isAdmin ? "ADMIN" : "USER", false
      ]);
      row = sheet.getLastRow();
      setUserField_(sheet, row, "MfaMethod", "EMAIL");
    } else {
      var existing = sheet.getRange(row, 1, 1, Math.max(sheet.getLastColumn(), 11)).getValues()[0];
      var savedName = String(existing[1] || "").trim() || identity.displayName;
      sheet.getRange(row, 2).setValue(savedName);
      if (!existing[4] && identity.picture) sheet.getRange(row, 5).setValue(identity.picture);
      sheet.getRange(row, 8).setValue(now);
      if (isAdmin) sheet.getRange(row, 10).setValue("ADMIN");
      if (!getUserField_(sheet, row, "MfaMethod")) setUserField_(sheet, row, "MfaMethod", "EMAIL");
    }

    var currentRows = sheet.getRange(row, 1, 1, Math.max(sheet.getLastColumn(), 11)).getValues()[0];
    var method = getMfaMethodForRow_(sheet, row);
    var secret = String(getUserField_(sheet, row, "AuthenticatorSecret") || "");
    var totpEnabled = method === "AUTHENTICATOR" &&
      truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled")) && Boolean(secret);

    if (totpEnabled) {
      return {
        status: "success",
        requiresAuthenticator: true,
        challengeToken: makeTotpLoginChallenge_(identity.email),
        message: "Enter the code from Google Authenticator to finish signing in."
      };
    }

    // Email verification is the selected method, and is also the temporary
    // fallback while a newly selected authenticator is not yet enrolled.
    var code = String(Math.floor(100000 + Math.random() * 900000));
    try {
      saveOtp(identity.email, code, "LOGIN");
      sendOtpEmail(identity.email, code, "LOGIN");
    } catch (mailError) {
      return { status: "error", message: "Could not send your verification code. Check Apps Script Mail permissions and try again." };
    }
    return {
      status: "success",
      requiresOtp: true,
      email: identity.email,
      mfaSetupRequired: method === "AUTHENTICATOR",
      message: "A verification code was sent to your email."
    };
  });
}

function registerUser(data) {
  return withScriptLock(function() {
    data = data || {};
    var sheet = getOrCreateSheet("Users");
    var email = String(data.email || "").trim().toLowerCase();
    var password = String(data.password || "");
    var displayName = String(data.displayName || email.split("@")[0]).trim().slice(0, 60);
    var avatarUrl = String(data.avatarUrl || "");
    if (avatarUrl.length > 48000) {
      return { status: "error", message: "Profile picture is too large. Please choose a smaller image." };
    }
    var bio = String(data.bio || "Available").trim().slice(0, 160);
    var mfaMethod = String(data.mfaMethod || "EMAIL").toUpperCase();
    if (mfaMethod !== "EMAIL" && mfaMethod !== "AUTHENTICATOR") {
      return { status: "error", message: "Choose Email verification or Google Authenticator." };
    }
    if (!email || !password) return { status: "error", message: "Email and password are required." };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { status: "error", message: "Enter a valid email address." };
    if (password.length < 8) return { status: "error", message: "Use a password with at least 8 characters." };

    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim().toLowerCase() === email) {
        return { status: "error", message: "Email already registered. Please log in." };
      }
    }

    var now = new Date().toISOString();
    var initialTheme = String(data.theme || "emerald").trim();
    var allowedThemes = ["emerald", "blue", "purple", "amber", "crimson", "teal", "cyan", "pink", "orange", "indigo", "lime"];
    if (allowedThemes.indexOf(initialTheme) < 0 && !/^#[0-9a-fA-F]{6}$/.test(initialTheme)) initialTheme = "emerald";
    var salt = Utilities.getUuid();
    var isAdmin = getAdminEmails().indexOf(email) >= 0;
    sheet.appendRow([email, displayName, hashPassword(password, salt), initialTheme, avatarUrl, bio, now, now, salt, isAdmin ? "ADMIN" : "USER", false]);
    var row = sheet.getLastRow();
    setUserField_(sheet, row, "MfaMethod", mfaMethod);
    SpreadsheetApp.flush();
    var sessionToken = createSession(email);
    return {
      status: "success",
      sessionToken: sessionToken,
      user: {
        email: email,
        displayName: displayName,
        theme: initialTheme,
        avatarUrl: avatarUrl,
        bio: bio,
        role: isAdmin ? "ADMIN" : "USER",
        mfaMethod: mfaMethod,
        mfaSetupRequired: mfaMethod === "AUTHENTICATOR"
      }
    };
  });
}

// RFC 6238 TOTP helpers compatible with Google Authenticator (SHA-1, 6 digits, 30s).
// The secret is unique per account. Keep the Apps Script spreadsheet restricted to trusted editors.
function generateTotpSecret_() {
  var hex = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "").toUpperCase();
  var bytes = [];
  for (var i = 0; i < 40; i += 2) bytes.push(parseInt(hex.substr(i, 2), 16));
  return base32Encode_(bytes);
}

function base32Encode_(bytes) {
  var alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
  var buffer = 0;
  var bitsLeft = 0;
  var output = "";
  for (var i = 0; i < bytes.length; i++) {
    buffer = (buffer << 8) | (bytes[i] & 255);
    bitsLeft += 8;
    while (bitsLeft >= 5) {
      output += alphabet[(buffer >>> (bitsLeft - 5)) & 31];
      bitsLeft -= 5;
      buffer = buffer & ((1 << bitsLeft) - 1);
    }
  }
  if (bitsLeft > 0) output += alphabet[(buffer << (5 - bitsLeft)) & 31];
  return output;
}

function base32Decode_(secret) {
  var alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
  var clean = String(secret || "").toUpperCase().replace(/[=\s-]/g, "");
  var buffer = 0;
  var bitsLeft = 0;
  var output = [];
  for (var i = 0; i < clean.length; i++) {
    var value = alphabet.indexOf(clean.charAt(i));
    if (value < 0) throw new Error("Invalid authenticator secret.");
    buffer = (buffer << 5) | value;
    bitsLeft += 5;
    if (bitsLeft >= 8) {
      var byteValue = (buffer >>> (bitsLeft - 8)) & 255;
      output.push(byteValue > 127 ? byteValue - 256 : byteValue);
      bitsLeft -= 8;
      buffer = buffer & ((1 << bitsLeft) - 1);
    }
  }
  return output;
}

function totpCodeAt_(secret, timestampMs) {
  var keyBytes = base32Decode_(secret);
  var counter = Math.floor(Number(timestampMs || Date.now()) / 30000);
  var message = new Array(8);
  for (var i = 7; i >= 0; i--) {
    var b = counter % 256;
    message[i] = b > 127 ? b - 256 : b;
    counter = Math.floor(counter / 256);
  }
  var digest = Utilities.computeHmacSha1Signature(message, keyBytes);
  var offset = digest[digest.length - 1] & 15;
  var binary = ((digest[offset] & 127) << 24) |
    ((digest[offset + 1] & 255) << 16) |
    ((digest[offset + 2] & 255) << 8) |
    (digest[offset + 3] & 255);
  binary = binary >>> 0;
  var code = String(binary % 1000000);
  while (code.length < 6) code = "0" + code;
  return code;
}

function verifyTotpCode_(secret, code) {
  code = String(code || "").trim();
  if (!/^\d{6}$/.test(code)) return false;
  var now = Date.now();
  // Allow one 30-second time step either side to accommodate clock drift.
  for (var offset = -1; offset <= 1; offset++) {
    if (totpCodeAt_(secret, now + offset * 30000) === code) return true;
  }
  return false;
}

function beginAuthenticatorSetup(data) {
  return withScriptLock(function() {
    var email = requireSessionEmail(data && data.sessionToken);
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "User account was not found." };
    if (truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled")) && getUserField_(sheet, row, "AuthenticatorSecret")) {
      return { status: "error", message: "Google Authenticator is already enabled for this account." };
    }
    var secret = generateTotpSecret_();
    setUserField_(sheet, row, "MfaMethod", "AUTHENTICATOR");
    setUserField_(sheet, row, "AuthenticatorPendingSecret", secret);
    setUserField_(sheet, row, "AuthenticatorPendingExpiresAt", Date.now() + 10 * 60 * 1000);
    var issuer = "Chat-E";
    var label = issuer + ":" + email;
    var otpauthUrl = "otpauth://totp/" + encodeURIComponent(label) +
      "?secret=" + secret + "&issuer=" + encodeURIComponent(issuer) +
      "&algorithm=SHA1&digits=6&period=30";
    return { status: "success", secret: secret, otpauthUrl: otpauthUrl, expiresInSeconds: 600 };
  });
}

function confirmAuthenticatorSetup(data) {
  return withScriptLock(function() {
    var email = requireSessionEmail(data && data.sessionToken);
    var code = String((data && data.code) || "").trim();
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "User account was not found." };
    var secret = String(getUserField_(sheet, row, "AuthenticatorPendingSecret") || "");
    var expires = Number(getUserField_(sheet, row, "AuthenticatorPendingExpiresAt") || 0);
    if (!secret || !expires || expires < Date.now()) {
      return { status: "error", message: "Authenticator setup expired. Start setup again." };
    }
    if (!verifyTotpCode_(secret, code)) return { status: "error", message: "That code is incorrect. Check Google Authenticator and try again." };
    setUserField_(sheet, row, "AuthenticatorSecret", secret);
    setUserField_(sheet, row, "TwoFactorEnabled", true);
    setUserField_(sheet, row, "AuthenticatorPendingSecret", "");
    setUserField_(sheet, row, "AuthenticatorPendingExpiresAt", "");
    setUserField_(sheet, row, "MfaMethod", "AUTHENTICATOR");
    SpreadsheetApp.flush();
    return { status: "success", enabled: true, method: "AUTHENTICATOR", message: "Google Authenticator is now enabled for sign-in." };
  });
}

function getMfaMethodForRow_(sheet, row) {
  var saved = String(getUserField_(sheet, row, "MfaMethod") || "").toUpperCase();
  if (saved === "EMAIL" || saved === "AUTHENTICATOR") return saved;
  var secret = String(getUserField_(sheet, row, "AuthenticatorSecret") || "");
  return truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled")) && secret
    ? "AUTHENTICATOR"
    : "EMAIL";
}

function getAuthenticatorStatus(data) {
  var email = requireSessionEmail(data && data.sessionToken);
  var sheet = getOrCreateSheet("Users");
  var row = findUserRow_(sheet, email);
  if (row < 0) return { status: "error", message: "User account was not found." };
  var enabled = truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled")) &&
    Boolean(getUserField_(sheet, row, "AuthenticatorSecret"));
  var method = getMfaMethodForRow_(sheet, row);
  return {
    status: "success",
    enabled: enabled,
    method: method,
    selectedMethod: method,
    pendingSetup: method === "AUTHENTICATOR" && !enabled
  };
}

function setMfaMethod(data) {
  return withScriptLock(function() {
    var email = requireSessionEmail(data && data.sessionToken);
    var method = String((data && data.method) || "").toUpperCase();
    if (method !== "EMAIL" && method !== "AUTHENTICATOR") {
      return { status: "error", message: "Choose Email verification or Google Authenticator." };
    }
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "User account was not found." };

    var enabled = truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled"));
    var secret = String(getUserField_(sheet, row, "AuthenticatorSecret") || "");
    var currentMethod = getMfaMethodForRow_(sheet, row);

    if (method === "AUTHENTICATOR") {
      if (enabled && secret) {
        setUserField_(sheet, row, "MfaMethod", "AUTHENTICATOR");
        return { status: "success", method: "AUTHENTICATOR", enabled: true };
      }
      // The frontend then calls beginAuthenticatorSetup() and confirms a live TOTP code.
      setUserField_(sheet, row, "MfaMethod", "AUTHENTICATOR");
      SpreadsheetApp.flush();
      return { status: "success", method: "AUTHENTICATOR", enabled: false, requiresSetup: true };
    }

    if (currentMethod === "AUTHENTICATOR" && enabled && secret) {
      var code = String((data && data.code) || "").trim();
      if (!verifyTotpCode_(secret, code)) {
        return { status: "error", message: "Enter a valid current Google Authenticator code before switching to Email verification." };
      }
    }

    setUserField_(sheet, row, "MfaMethod", "EMAIL");
    setUserField_(sheet, row, "TwoFactorEnabled", false);
    setUserField_(sheet, row, "AuthenticatorSecret", "");
    setUserField_(sheet, row, "AuthenticatorPendingSecret", "");
    setUserField_(sheet, row, "AuthenticatorPendingExpiresAt", "");
    SpreadsheetApp.flush();
    return { status: "success", method: "EMAIL", enabled: false };
  });
}

function disableAuthenticator(data) {
  return withScriptLock(function() {
    var email = requireSessionEmail(data && data.sessionToken);
    var code = String((data && data.code) || "").trim();
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "User account was not found." };
    var secret = String(getUserField_(sheet, row, "AuthenticatorSecret") || "");
    if (!truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled")) || !secret) {
      return { status: "error", message: "Google Authenticator is not enabled." };
    }
    if (!verifyTotpCode_(secret, code)) return { status: "error", message: "The authenticator code is incorrect." };
    setUserField_(sheet, row, "TwoFactorEnabled", false);
    setUserField_(sheet, row, "AuthenticatorSecret", "");
    setUserField_(sheet, row, "AuthenticatorPendingSecret", "");
    setUserField_(sheet, row, "AuthenticatorPendingExpiresAt", "");
    setUserField_(sheet, row, "MfaMethod", "EMAIL");
    SpreadsheetApp.flush();
    return { status: "success", enabled: false, method: "EMAIL", message: "Google Authenticator has been disabled. Email verification will be used at sign-in." };
  });
}

function makeTotpLoginChallenge_(email) {
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put("echat_totp_login_" + token, String(email).toLowerCase(), 300);
  return token;
}

function verifyLoginAuthenticator(data) {
  return withScriptLock(function() {
    var challengeToken = String((data && data.challengeToken) || "").trim();
    var code = String((data && data.code) || "").trim();
    if (!challengeToken || !/^\d{6}$/.test(code)) return { status: "error", message: "Enter the six-digit code from Google Authenticator." };
    var cache = CacheService.getScriptCache();
    var email = cache.get("echat_totp_login_" + challengeToken);
    if (!email) return { status: "error", message: "This sign-in request expired. Please sign in again." };
    var attemptKey = "echat_totp_attempts_" + challengeToken;
    var attempts = Number(cache.get(attemptKey) || 0);
    if (attempts >= 5) {
      cache.remove("echat_totp_login_" + challengeToken);
      cache.remove(attemptKey);
      return { status: "error", message: "Too many incorrect codes. Please sign in again." };
    }
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "Account not found." };
    var secret = String(getUserField_(sheet, row, "AuthenticatorSecret") || "");
    var enabled = truthySheetValue_(getUserField_(sheet, row, "TwoFactorEnabled"));
    var selectedMethod = getMfaMethodForRow_(sheet, row);
    if (selectedMethod !== "AUTHENTICATOR" || !enabled || !secret || !verifyTotpCode_(secret, code)) {
      cache.put(attemptKey, String(attempts + 1), 300);
      return { status: "error", message: "The authenticator code is incorrect or expired." };
    }
    cache.remove("echat_totp_login_" + challengeToken);
    cache.remove(attemptKey);
    var rows = sheet.getDataRange().getValues();
    sheet.getRange(row, 8).setValue(new Date().toISOString());
    var isAdmin = getAdminEmails().indexOf(email) >= 0;
    var sessionToken = createSession(email);
    return {
      status: "success",
      sessionToken: sessionToken,
      user: {
        email: email,
        displayName: rows[row - 1][1],
        theme: rows[row - 1][3] || "emerald",
        avatarUrl: rows[row - 1][4] || "",
        bio: rows[row - 1][5] || "Available",
        role: isAdmin ? "ADMIN" : "USER",
        twoFactorEnabled: true,
        mfaMethod: "AUTHENTICATOR"
      }
    };
  });
}

function loginUser(data) {
  return withScriptLock(function() {
    var sheet = getOrCreateSheet("Users");
    var email = String((data && data.email) || "").trim().toLowerCase();
    var password = String((data && data.password) || "");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim().toLowerCase() !== email) continue;
      var salt = rows[i][8] || "";
      var stored = String(rows[i][2] || "");
      var valid = salt ? stored === hashPassword(password, salt) : stored === password;
      if (!valid) return { status: "error", message: "Incorrect email or password." };
      if (!salt) {
        salt = Utilities.getUuid();
        sheet.getRange(i + 1, 3).setValue(hashPassword(password, salt));
        sheet.getRange(i + 1, 9).setValue(salt);
      }

      var method = getMfaMethodForRow_(sheet, i + 1);
      var totpSecret = String(getUserField_(sheet, i + 1, "AuthenticatorSecret") || "");
      var totpEnabled = method === "AUTHENTICATOR" &&
        truthySheetValue_(getUserField_(sheet, i + 1, "TwoFactorEnabled")) && Boolean(totpSecret);
      if (totpEnabled) {
        return {
          status: "success",
          requiresAuthenticator: true,
          challengeToken: makeTotpLoginChallenge_(email),
          message: "Enter the code from Google Authenticator to finish signing in."
        };
      }

      // Email is the user's selected method, or the safe temporary fallback
      // until they finish enrolling the authenticator they selected.
      var code = String(Math.floor(100000 + Math.random() * 900000));
      try {
        saveOtp(email, code, "LOGIN");
        sendOtpEmail(email, code, "LOGIN");
      } catch (mailError) {
        return { status: "error", message: "Could not send your verification code. Check Apps Script Mail permissions and try again." };
      }
      return {
        status: "success",
        requiresOtp: true,
        email: email,
        mfaSetupRequired: method === "AUTHENTICATOR",
        message: "A verification code was sent to your email."
      };
    }
    return { status: "error", message: "Incorrect email or password." };
  });
}

function verifyLoginOtp(data) {
  return withScriptLock(function() {
    var email = String((data && data.email) || "").trim().toLowerCase();
    var code = String((data && data.code) || "").trim();
    if (!email || !/^\d{6}$/.test(code)) return { status: "error", message: "Enter the six-digit verification code." };
    if (!verifyOtpRecord(email, code, "LOGIN")) return { status: "error", message: "The code is incorrect or has expired." };
    var sheet = getOrCreateSheet("Users");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim().toLowerCase() !== email) continue;
      var method = getMfaMethodForRow_(sheet, i + 1);
      var enabledTotp = method === "AUTHENTICATOR" &&
        truthySheetValue_(getUserField_(sheet, i + 1, "TwoFactorEnabled")) &&
        Boolean(getUserField_(sheet, i + 1, "AuthenticatorSecret"));
      if (enabledTotp) return { status: "error", message: "This account uses Google Authenticator. Sign in with its current code." };
      sheet.getRange(i + 1, 8).setValue(new Date().toISOString());
      var isAdmin = getAdminEmails().indexOf(email) >= 0;
      var sessionToken = createSession(email);
      return {
        status: "success",
        sessionToken: sessionToken,
        user: {
          email: email,
          displayName: rows[i][1],
          theme: rows[i][3] || "emerald",
          avatarUrl: rows[i][4] || "",
          bio: rows[i][5] || "Available",
          role: isAdmin ? "ADMIN" : "USER",
          mfaMethod: method,
          mfaSetupRequired: method === "AUTHENTICATOR"
        }
      };
    }
    return { status: "error", message: "Account not found." };
  });
}

function forgotPassword(data) {
  return withScriptLock(function() {
    var email = String(data.email || "").trim().toLowerCase();
    if (!email) return { status: "error", message: "Enter your email address." };
    var users = getOrCreateSheet("Users").getDataRange().getValues();
    var exists = users.some(function(row, index) { return index > 0 && String(row[0]).toLowerCase() === email; });
    if (!exists) return { status: "error", message: "No account found with that email address." };
    var code = String(Math.floor(100000 + Math.random() * 900000));
    try { saveOtp(email, code, "RESET"); sendOtpEmail(email, code, "RESET"); }
    catch (err) { return { status: "error", message: "Could not send reset code. Check Mail permissions." }; }
    return { status: "success", requiresOtp: true, message: "A password reset code was sent to your email." };
  });
}

function completePasswordReset(data) {
  return withScriptLock(function() {
    var email = String(data.email || "").trim().toLowerCase();
    var code = String(data.code || "").trim();
    var password = String(data.newPassword || "");
    if (password.length < 8) return { status: "error", message: "Use at least 8 characters for your new password." };
    if (!verifyOtpRecord(email, code, "RESET")) return { status: "error", message: "The reset code is incorrect or expired." };
    var sheet = getOrCreateSheet("Users");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase() === email) {
        var salt = Utilities.getUuid();
        sheet.getRange(i + 1, 3).setValue(hashPassword(password, salt));
        sheet.getRange(i + 1, 9).setValue(salt);
        return { status: "success", message: "Password updated. Please sign in again." };
      }
    }
    return { status: "error", message: "Account not found." };
  });
}

function addUser(data) {
  return withScriptLock(function() {
    var owner = requireSessionEmail(data.sessionToken);
    var targetEmail = (data.targetEmail || "").trim().toLowerCase();
    var nickname = (data.targetName || "").toString().trim().slice(0, 60);
    if (!targetEmail) return { status: "error", message: "Contact email is required." };
    if (targetEmail === owner) return { status: "error", message: "You cannot add yourself as a contact." };

    var userSheet = getOrCreateSheet("Users");
    var userRows = userSheet.getDataRange().getValues();
    var registered = false;
    for (var i = 1; i < userRows.length; i++) {
      if (userRows[i][0].toString().toLowerCase() === targetEmail) { registered = true; break; }
    }
    if (!registered) return { status: "error", message: "That email does not have an Echat account yet. Ask them to register first." };

    var contactSheet = getOrCreateSheet("Contacts");
    var contactRows = contactSheet.getDataRange().getValues();
    for (var j = 1; j < contactRows.length; j++) {
      if (contactRows[j][0].toString().toLowerCase() === owner && contactRows[j][1].toString().toLowerCase() === targetEmail) {
        if (nickname) contactSheet.getRange(j + 1, 3).setValue(nickname);
        return { status: "success", message: "This contact is already in your list." };
      }
    }

    contactSheet.appendRow([owner, targetEmail, nickname, false, false, "General", new Date().toISOString()]);
    return { status: "success" };
  });
}

function setTheme(data) {
  var email = requireSessionEmail(data.sessionToken);
  var sheet = getOrCreateSheet("Users");
  var theme = String(data.theme || "").trim();
  var allowedNames = ["emerald", "blue", "purple", "amber", "crimson", "teal", "cyan", "pink", "orange", "indigo", "lime"];
  if (allowedNames.indexOf(theme) < 0 && !/^#[0-9a-fA-F]{6}$/.test(theme)) {
    return { status: "error", message: "Choose a supported theme colour." };
  }
  var row = findUserRow_(sheet, email);
  if (row < 0) return { status: "error", message: "User not found" };
  sheet.getRange(row, 4).setValue(theme);
  return { status: "success", theme: theme };
}

function getWallpaper(data) {
  var email = requireSessionEmail(data && data.sessionToken);
  var sheet = getOrCreateSheet("Users");
  var row = findUserRow_(sheet, email);
  if (row < 0) return { status: "error", message: "User not found." };
  return { status: "success", wallpaper: String(getUserField_(sheet, row, "Wallpaper") || "wp-default") };
}

function setWallpaper(data) {
  return withScriptLock(function() {
    var email = requireSessionEmail(data && data.sessionToken);
    var sheet = getOrCreateSheet("Users");
    var row = findUserRow_(sheet, email);
    if (row < 0) return { status: "error", message: "User not found." };

    var value = String((data && data.wallpaper) || "wp-default").trim();
    if (value.length > 5000000) return { status: "error", message: "Wallpaper data is too large. Please choose a smaller image." };
    var presets = ["wp-default", "wp-midnight", "wp-emerald-glow", "wp-aurora", "wp-dots"];
    var oldFileId = String(getUserField_(sheet, row, "WallpaperFileId") || "");
    var savedValue = value;
    var newFile = null;

    if (presets.indexOf(value) >= 0) {
      savedValue = value;
    } else {
      var match = value.match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/i);
      if (!match) return { status: "error", message: "Choose a built-in wallpaper or upload a JPEG, PNG or WEBP image." };
      if (match[2].length > 4700000) return { status: "error", message: "Wallpaper is too large. Please use a smaller image." };
      var bytes = Utilities.base64Decode(match[2]);
      if (bytes.length > 3500000) return { status: "error", message: "Wallpaper exceeds the 3.5 MB limit." };
      var extension = match[1].toLowerCase().indexOf("png") >= 0 ? "png" : (match[1].toLowerCase().indexOf("webp") >= 0 ? "webp" : "jpg");
      var blob = Utilities.newBlob(bytes, match[1].toLowerCase(), "Chat-E-Wallpaper-" + Utilities.getUuid() + "." + extension);
      newFile = DriveApp.createFile(blob);
      try {
        // The image must be fetchable from browsers signed in with different accounts.
        // Anyone holding the unguessable Drive link can view this wallpaper image.
        newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareError) {
        newFile.setTrashed(true);
        return { status: "error", message: "Google Drive sharing is restricted. Allow anyone-with-link viewing for wallpaper images or choose a built-in wallpaper." };
      }
      savedValue = "https://drive.google.com/thumbnail?id=" + newFile.getId() + "&sz=w1600";
    }

    setUserField_(sheet, row, "Wallpaper", savedValue);
    setUserField_(sheet, row, "WallpaperFileId", newFile ? newFile.getId() : "");
    SpreadsheetApp.flush();

    if (oldFileId && (!newFile || oldFileId !== newFile.getId())) {
      try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (cleanupError) {}
    }
    return { status: "success", wallpaper: savedValue };
  });
}

function sendMessage(data) {
  return withScriptLock(function() {
    var sender = requireSessionEmail(data.sessionToken);
    var recipient = (data.recipientEmail || "").trim().toLowerCase();
    var text = String(data.text || "").slice(0, 5000);
    var mediaUrl = String(data.mediaUrl || "");
    var pollData = String(data.pollData || "");
    var scheduledFor = String(data.scheduledFor || "");
    var expiresAt = String(data.expiresAt || "");
    var replyTo = String(data.replyTo || "");
    var forwardedFrom = String(data.forwardedFrom || "");

    var userRows = getOrCreateSheet("Users").getDataRange().getValues();
    var recipientExists = userRows.some(function(r, idx) { return idx > 0 && String(r[0]).toLowerCase() === recipient; });
    if (!recipientExists) return { status: "error", message: "Recipient must be a registered user." };

    var contacts = getOrCreateSheet("Contacts").getDataRange().getValues();
    for (var c = 1; c < contacts.length; c++) {
      if (String(contacts[c][0]).toLowerCase() === recipient && String(contacts[c][1]).toLowerCase() === sender && (contacts[c][4] === true || contacts[c][4] === "TRUE")) {
        return { status: "error", message: "This user has blocked you." };
      }
    }

    var sheet = getOrCreateSheet("Messages");
    var messageId = Utilities.getUuid();
    var timestamp = new Date().toISOString();

    sheet.appendRow([messageId, sender, recipient, text, mediaUrl, pollData, scheduledFor, timestamp, false, false, false, "", expiresAt, replyTo, forwardedFrom, false]);

    if (recipient === "aria@echat.ai") {
      triggerAiReply(sender, text);
    }

    var syncTs = bumpConversationTimestamp(sender, recipient);
    return { status: "success", messageId: messageId, lastSync: syncTs };
  });
}

function triggerAiReply(userEmail, userText) {
  var sheet = getOrCreateSheet("Messages");
  var messageId = Utilities.getUuid();
  var timestamp = new Date().toISOString();

  var aiResponses = [
    "That sounds awesome! Tell me more.",
    "I'm testing out Echat right now, everything is lightning fast!",
    "Your Google Sheets backend architecture is rock solid.",
    "That's a fantastic idea. How should we build the next feature?",
    "Voice and video calls are secured with WebRTC encryption! 🔒"
  ];
  var randomReply = aiResponses[Math.floor(Math.random() * aiResponses.length)];
  if (userText.toLowerCase().indexOf("hello") >= 0 || userText.toLowerCase().indexOf("hi") >= 0) {
    randomReply = "Hello! I'm Aria, your built-in AI assistant. Ready for a secure call or chat?";
  }

  sheet.appendRow([messageId, "aria@echat.ai", userEmail, randomReply, "", "", "", timestamp, false, false, false, "", "", "", "", false]);
}

function shareFileWithTarget(file, recipientEmail, groupId) {
  if (groupId) {
    var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
    var emails = [];
    for (var i = 1; i < members.length; i++) {
      if (members[i][0] === groupId) {
        var mEmail = String(members[i][1] || "").trim().toLowerCase();
        if (mEmail) emails.push(mEmail);
      }
    }
    if (emails.length) file.addViewers(emails);
  } else if (recipientEmail) {
    file.addViewer(recipientEmail);
  }
}

function uploadVoiceNote(data) {
  try {
    var sender = requireSessionEmail(data.sessionToken);
    var recipient = (data.recipientEmail || "").trim().toLowerCase();
    var groupId = String(data.groupId || "").trim();
    var base64 = data.base64 || "";
    var mimeType = (data.mimeType || "audio/webm").toString().toLowerCase();

    if ((!recipient && !groupId) || sender === recipient || !base64) {
      return { status: "error", message: "Target and audio data are required." };
    }
    if (!/^audio\/(webm|ogg|mp4|mpeg|wav)(;.*)?$/.test(mimeType)) {
      return { status: "error", message: "Unsupported audio format." };
    }
    if (base64.length > 4700000) {
      return { status: "error", message: "Voice note is too large. Please record a shorter note." };
    }

    if (groupId) {
      var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
      var inGroup = members.some(function(r, i) { return i > 0 && r[0] === groupId && String(r[1]).toLowerCase() === sender; });
      if (!inGroup) return { status: "error", message: "You are not a member of this group." };
    } else {
      var users = getOrCreateSheet("Users").getDataRange().getValues();
      var recipientExists = users.some(function(r, i) { return i > 0 && String(r[0]).toLowerCase() === recipient; });
      if (!recipientExists) return { status: "error", message: "Recipient must be registered first." };
      var contactRows = getOrCreateSheet("Contacts").getDataRange().getValues();
      if (contactRows.some(function(r, i) { return i > 0 && String(r[0]).toLowerCase() === recipient && String(r[1]).toLowerCase() === sender && (r[4] === true || r[4] === "TRUE"); })) {
        return { status: "error", message: "This user has blocked you." };
      }
    }

    var bytes = Utilities.base64Decode(base64);
    if (bytes.length > 3500000) {
      return { status: "error", message: "Voice note exceeds the 3.5 MB limit." };
    }
    var extension = mimeType.indexOf("ogg") >= 0 ? "ogg" : (mimeType.indexOf("mp4") >= 0 ? "m4a" : (mimeType.indexOf("mpeg") >= 0 ? "mp3" : (mimeType.indexOf("wav") >= 0 ? "wav" : "webm")));
    var blob = Utilities.newBlob(bytes, mimeType.split(";")[0], "Echat-Voice-" + Utilities.getUuid() + "." + extension);
    var file = DriveApp.createFile(blob);
    try {
      shareFileWithTarget(file, recipient, groupId);
    } catch (shareError) {
      file.setTrashed(true);
      return { status: "error", message: "Google Drive could not share this recording. Check that recipient emails are valid Google accounts." };
    }
    return {
      status: "success",
      fileId: file.getId(),
      url: "https://drive.google.com/uc?export=download&id=" + file.getId()
    };
  } catch (err) {
    return { status: "error", message: "Voice note upload failed: " + err.message };
  }
}

function uploadChatFile(data) {
  try {
    var sender = requireSessionEmail(data.sessionToken);
    var recipient = String(data.recipientEmail || "").trim().toLowerCase();
    var groupId = String(data.groupId || "").trim();
    var name = String(data.fileName || "attachment").replace(/[\\/:*?"<>|]/g, "_").slice(0, 100);
    var mime = String(data.mimeType || "application/octet-stream");
    var base64 = String(data.base64 || "");
    var allowedMime = /^(image\/(jpeg|png|gif|webp)|video\/(mp4|webm)|audio\/(webm|ogg|mp4|mpeg|wav)|application\/pdf|application\/vnd\.openxmlformats-officedocument\.(wordprocessingml\.document|spreadsheetml\.sheet)|application\/msword|application\/vnd\.ms-excel|text\/plain|application\/zip)$/i;

    if (!allowedMime.test(mime)) return { status: "error", message: "This file type is not allowed." };
    if ((!recipient && !groupId) || !base64 || base64.length > 6500000) return { status: "error", message: "Missing data or file too large (maximum about 4.5 MB)." };

    if (groupId) {
      var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
      var inGroup = members.some(function(r, i) { return i > 0 && r[0] === groupId && String(r[1]).toLowerCase() === sender; });
      if (!inGroup) return { status: "error", message: "You are not a member of this group." };
    } else {
      var users = getOrCreateSheet("Users").getDataRange().getValues();
      var exists = users.some(function(r, i) { return i > 0 && String(r[0]).toLowerCase() === recipient; });
      if (!exists) return { status: "error", message: "Recipient must be a registered user." };
      var contactRows = getOrCreateSheet("Contacts").getDataRange().getValues();
      if (contactRows.some(function(r, i) { return i > 0 && String(r[0]).toLowerCase() === recipient && String(r[1]).toLowerCase() === sender && (r[4] === true || r[4] === "TRUE"); })) {
        return { status: "error", message: "This user has blocked you." };
      }
    }

    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, name);
    var file = DriveApp.createFile(blob);
    try {
      shareFileWithTarget(file, recipient, groupId);
    } catch (shareErr) {
      file.setTrashed(true);
      throw shareErr;
    }
    return { status: "success", url: file.getUrl(), fileId: file.getId(), fileName: name, mimeType: mime };
  } catch (err) {
    return { status: "error", message: "Upload failed: " + err.message };
  }
}

function safeJsonParse(value, fallback) {
  try {
    if (value === "" || value === null || value === undefined) return fallback;
    return typeof value === "string" ? JSON.parse(value) : value;
  } catch (err) {
    return fallback;
  }
}

function getRtcConfig(sessionToken) {
  requireSessionEmail(sessionToken);
  var props = PropertiesService.getScriptProperties();
  var stunRaw = props.getProperty("ECHAT_STUN_URLS") || "stun:stun.l.google.com:19302";
  var turnRaw = props.getProperty("ECHAT_TURN_URLS") || "";
  var iceServers = [];

  stunRaw.split(",").map(function(v) { return v.trim(); }).filter(Boolean).forEach(function(url) {
    iceServers.push({ urls: url });
  });

  var turnUrls = turnRaw.split(",").map(function(v) { return v.trim(); }).filter(Boolean);
  if (turnUrls.length) {
    var username = props.getProperty("ECHAT_TURN_USERNAME") || "";
    var credential = props.getProperty("ECHAT_TURN_CREDENTIAL") || "";
    if (!username || !credential) {
      return { status: "error", message: "TURN server URLs are configured but TURN username/credential are missing." };
    }
    iceServers.push({ urls: turnUrls, username: username, credential: credential });
  }

  return {
    status: "success",
    iceServers: iceServers,
    iceTransportPolicy: "all"
  };
}

function signalCall(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var sheet = getOrCreateSheet("Calls");
    var rows = sheet.getDataRange().getValues();
    var actionType = String(data.callAction || "");
    var recipient = String(data.recipientEmail || "").trim().toLowerCase();
    var callId = String(data.callId || "").trim();
    var history = getOrCreateSheet("CallHistory");

    if (actionType === "offer") {
      if (!recipient || user === recipient || !data.signal) {
        return { status: "error", message: "A valid recipient and WebRTC offer are required." };
      }

      var userRows = getOrCreateSheet("Users").getDataRange().getValues();
      var recipientExists = userRows.some(function(r, i) {
        return i > 0 && String(r[0]).toLowerCase() === recipient;
      });
      if (!recipientExists) return { status: "error", message: "Recipient account was not found." };

      var contactRows = getOrCreateSheet("Contacts").getDataRange().getValues();
      var blocked = contactRows.some(function(r, i) {
        return i > 0 &&
          String(r[0]).toLowerCase() === recipient &&
          String(r[1]).toLowerCase() === user &&
          (r[4] === true || r[4] === "TRUE");
      });
      if (blocked) return { status: "error", message: "This user has blocked you." };

      // Do not create multiple simultaneous calls involving the same account.
      for (var a = rows.length - 1; a >= 1; a--) {
        var oldCaller = String(rows[a][1]).toLowerCase();
        var oldRecipient = String(rows[a][2]).toLowerCase();
        var oldStatus = String(rows[a][6]);
        var oldTime = new Date(rows[a][7]).getTime();
        var isFresh = isFinite(oldTime) && Date.now() - oldTime < 120000;
        if ((oldCaller === user || oldRecipient === user || oldCaller === recipient || oldRecipient === recipient) &&
            (oldStatus === "RINGING" || oldStatus === "CONNECTED") && isFresh) {
          return { status: "error", message: "One of these users is already in a call." };
        }
      }

      var newCallId = Utilities.getUuid();
      var startedAt = new Date().toISOString();
      var callType = data.callType === "video" ? "video" : "audio";
      sheet.appendRow([
        newCallId, user, recipient, callType, JSON.stringify(data.signal), "",
        "RINGING", startedAt, "[]", "[]"
      ]);
      history.appendRow([newCallId, user, recipient, callType, startedAt, "", "RINGING"]);
      return { status: "success", callId: newCallId };
    }

    if (actionType === "answer") {
      if (!callId || !data.signal) return { status: "error", message: "Call ID and WebRTC answer are required." };
      for (var i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) !== callId) continue;
        if (String(rows[i][2]).toLowerCase() !== user) return { status: "error", message: "Only the invited recipient can answer this call." };
        if (String(rows[i][6]) !== "RINGING") return { status: "error", message: "The call is no longer ringing." };
        sheet.getRange(i + 1, 6).setValue(JSON.stringify(data.signal));
        sheet.getRange(i + 1, 7).setValue("CONNECTED");
        for (var hi = history.getLastRow(); hi >= 2; hi--) {
          if (String(history.getRange(hi, 1).getValue()) === callId) {
            history.getRange(hi, 7).setValue("CONNECTED");
            break;
          }
        }
        return { status: "success", callId: callId };
      }
      return { status: "error", message: "Call not found." };
    }

    if (actionType === "candidate") {
      if (!callId || !data.candidate) return { status: "error", message: "Call ID and ICE candidate are required." };
      var candidateJson = JSON.stringify(data.candidate);
      if (candidateJson.length > 12000) return { status: "error", message: "ICE candidate is too large." };

      for (var c = rows.length - 1; c >= 1; c--) {
        if (String(rows[c][0]) !== callId) continue;
        var callerEmail = String(rows[c][1]).toLowerCase();
        var recipientEmail = String(rows[c][2]).toLowerCase();
        if (user !== callerEmail && user !== recipientEmail) {
          return { status: "error", message: "You are not a participant in this call." };
        }
        if (String(rows[c][6]) !== "RINGING" && String(rows[c][6]) !== "CONNECTED") {
          return { status: "error", message: "This call is no longer active." };
        }

        // Column 9 contains caller ICE; column 10 contains recipient ICE.
        var candidateColumn = user === callerEmail ? 9 : 10;
        var candidates = safeJsonParse(sheet.getRange(c + 1, candidateColumn).getValue(), []);
        if (!Array.isArray(candidates)) candidates = [];
        if (candidates.length >= 100) return { status: "error", message: "ICE candidate limit reached for this call." };
        candidates.push(data.candidate);
        sheet.getRange(c + 1, candidateColumn).setValue(JSON.stringify(candidates));
        return { status: "success", callId: callId };
      }
      return { status: "error", message: "Call not found." };
    }

    if (actionType === "end") {
      if (!callId) return { status: "error", message: "Call ID is required to end a call." };
      for (var j = rows.length - 1; j >= 1; j--) {
        if (String(rows[j][0]) !== callId) continue;
        var rowCaller = String(rows[j][1]).toLowerCase();
        var rowRecipient = String(rows[j][2]).toLowerCase();
        if (rowCaller !== user && rowRecipient !== user) return { status: "error", message: "You are not a participant in this call." };
        if (String(rows[j][6]) === "ENDED") return { status: "success", callId: callId };

        var previousStatus = String(rows[j][6]);
        var finalStatus = previousStatus === "CONNECTED" ? "ENDED" : (rowRecipient === user ? "DECLINED" : "MISSED");
        sheet.getRange(j + 1, 7).setValue("ENDED");
        for (var h = history.getLastRow(); h >= 2; h--) {
          if (String(history.getRange(h, 1).getValue()) === callId) {
            history.getRange(h, 6).setValue(new Date().toISOString());
            history.getRange(h, 7).setValue(finalStatus);
            break;
          }
        }
        return { status: "success", callId: callId, callStatus: finalStatus };
      }
      return { status: "error", message: "Call not found." };
    }

    return { status: "error", message: "Invalid call action." };
  });
}

function checkCalls(sessionToken) {
  return checkIncomingCalls(sessionToken);
}

function checkIncomingCalls(sessionToken) {
  var email = requireSessionEmail(sessionToken);
  var sheet = getOrCreateSheet("Calls");
  var rows = sheet.getDataRange().getValues();
  var now = Date.now();
  var history = getOrCreateSheet("CallHistory");

  // Examine the newest call involving this account first. Returning terminal
  // states is important: clients must be told when a call was declined,
  // missed, expired, or ended instead of being left ringing forever.
  for (var i = rows.length - 1; i >= 1; i--) {
    var caller = String(rows[i][1] || "").toLowerCase();
    var recipient = String(rows[i][2] || "").toLowerCase();
    if (caller !== email && recipient !== email) continue;

    var callId = String(rows[i][0] || "");
    var status = String(rows[i][6] || "").toUpperCase();
    var startedMs = new Date(rows[i][7]).getTime();
    var callType = String(rows[i][3] || "audio");

    // Expire unanswered calls after 60 seconds and update call history once.
    if (status === "RINGING" && isFinite(startedMs) && now - startedMs > 60000) {
      sheet.getRange(i + 1, 7).setValue("ENDED");
      status = "ENDED";
      for (var eh = history.getLastRow(); eh >= 2; eh--) {
        if (String(history.getRange(eh, 1).getValue()) === callId) {
          if (!history.getRange(eh, 6).getValue()) {
            history.getRange(eh, 6).setValue(new Date().toISOString());
            history.getRange(eh, 7).setValue("MISSED");
          }
          break;
        }
      }
    }

    var offerCandidates = safeJsonParse(rows[i][8], []);
    var answerCandidates = safeJsonParse(rows[i][9], []);
    if (!Array.isArray(offerCandidates)) offerCandidates = [];
    if (!Array.isArray(answerCandidates)) answerCandidates = [];

    var common = {
      callId: callId,
      callerEmail: caller,
      recipientEmail: recipient,
      callType: callType,
      offerCandidates: offerCandidates,
      answerCandidates: answerCandidates
    };

    if (status === "ENDED" || status === "DECLINED" || status === "MISSED" || status === "FAILED") {
      common.status = "ended";
      common.callStatus = status;
      // Also expose the final history status (MISSED/DECLINED/ENDED) when
      // the Calls row only stores the common ENDED state.
      for (var fh = history.getLastRow(); fh >= 2; fh--) {
        if (String(history.getRange(fh, 1).getValue()) === callId) {
          common.callStatus = String(history.getRange(fh, 7).getValue() || status);
          break;
        }
      }
      return common;
    }

    if (status === "RINGING" && recipient === email) {
      common.status = "incoming";
      common.signal = safeJsonParse(rows[i][4], null);
      return common;
    }
    if (status === "RINGING" && caller === email) {
      common.status = "ringing";
      return common;
    }
    if (status === "CONNECTED" && caller === email) {
      common.status = "connected";
      common.signal = safeJsonParse(rows[i][5], null);
      return common;
    }
    if (status === "CONNECTED" && recipient === email) {
      common.status = "active";
      return common;
    }
  }
  return { status: "idle" };
}

function votePoll(data) {
  return withScriptLock(function() {
    var voterEmail = requireSessionEmail(data.sessionToken);
    var messageId = data.messageId;
    var optionIndex = data.optionIndex;
    var sheet = getOrCreateSheet("Messages");
    var rows = sheet.getDataRange().getValues();

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === messageId) {
        var s = String(rows[i][1]).toLowerCase();
        var r = String(rows[i][2]).toLowerCase();
        if (voterEmail !== s && voterEmail !== r) return { status: "error", message: "Unauthorized." };
        try {
          var poll = JSON.parse(rows[i][5]);
          if (!poll.votes) poll.votes = {};
          poll.votes[voterEmail] = optionIndex;
          sheet.getRange(i + 1, 6).setValue(JSON.stringify(poll));
          bumpConversationTimestamp(s, r);
          return { status: "success", poll: poll };
        } catch (e) {
          return { status: "error", message: "Invalid poll structure" };
        }
      }
    }
    return { status: "error", message: "Message not found" };
  });
}

function editMessage(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var messageId = data.messageId;
    var newText = String(data.newText || "").trim().slice(0, 5000);
    if (!newText) return { status: "error", message: "Message text cannot be empty." };

    var sheet = getOrCreateSheet("Messages");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === messageId) {
        if (String(rows[i][1]).toLowerCase() !== user) return { status: "error", message: "You can only edit your own messages." };
        sheet.getRange(i + 1, 4).setValue(newText);
        sheet.getRange(i + 1, 10).setValue(true);
        bumpConversationTimestamp(rows[i][1], rows[i][2]);
        return { status: "success" };
      }
    }

    var groupSheet = getOrCreateSheet("GroupMessages");
    var groupRows = groupSheet.getDataRange().getValues();
    for (var g = 1; g < groupRows.length; g++) {
      if (groupRows[g][0] === messageId) {
        if (String(groupRows[g][2]).toLowerCase() !== user) return { status: "error", message: "You can only edit your own messages." };
        groupSheet.getRange(g + 1, 4).setValue(newText);
        groupSheet.getRange(g + 1, 10).setValue(true);
        bumpGroupTimestamp(groupRows[g][1]);
        return { status: "success" };
      }
    }
    return { status: "error", message: "Message not found" };
  });
}

function deleteMessage(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var messageId = data.messageId;

    var sheet = getOrCreateSheet("Messages");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === messageId) {
        if (String(rows[i][1]).toLowerCase() !== user) return { status: "error", message: "You can only delete your own messages." };
        sheet.getRange(i + 1, 11).setValue(true);
        sheet.getRange(i + 1, 4).setValue("This message was deleted");
        sheet.getRange(i + 1, 5).setValue("");
        sheet.getRange(i + 1, 6).setValue("");
        sheet.getRange(i + 1, 16).setValue(false);
        bumpConversationTimestamp(rows[i][1], rows[i][2]);
        return { status: "success" };
      }
    }

    var groupSheet = getOrCreateSheet("GroupMessages");
    var groupRows = groupSheet.getDataRange().getValues();
    for (var g = 1; g < groupRows.length; g++) {
      if (groupRows[g][0] === messageId) {
        if (String(groupRows[g][2]).toLowerCase() !== user) return { status: "error", message: "You can only delete your own messages." };
        groupSheet.getRange(g + 1, 9).setValue(true);
        groupSheet.getRange(g + 1, 4).setValue("This message was deleted");
        groupSheet.getRange(g + 1, 11).setValue(false);
        bumpGroupTimestamp(groupRows[g][1]);
        return { status: "success" };
      }
    }
    return { status: "error", message: "Message not found" };
  });
}

function reactMessage(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var messageId = data.messageId;
    var reaction = String(data.reaction || "").slice(0, 16);

    var sheet = getOrCreateSheet("Messages");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === messageId) {
        var s = String(rows[i][1]).toLowerCase();
        var r = String(rows[i][2]).toLowerCase();
        if (user !== s && user !== r) return { status: "error", message: "Unauthorized." };
        sheet.getRange(i + 1, 12).setValue(reaction);
        bumpConversationTimestamp(s, r);
        return { status: "success" };
      }
    }
    var groupSheet = getOrCreateSheet("GroupMessages");
    var groupRows = groupSheet.getDataRange().getValues();
    for (var g = 1; g < groupRows.length; g++) {
      if (groupRows[g][0] === messageId) {
        var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
        var inGroup = members.some(function(m, idx) { return idx > 0 && m[0] === groupRows[g][1] && String(m[1]).toLowerCase() === user; });
        if (!inGroup) return { status: "error", message: "Unauthorized." };
        groupSheet.getRange(g + 1, 8).setValue(reaction);
        bumpGroupTimestamp(groupRows[g][1]);
        return { status: "success" };
      }
    }
    return { status: "error", message: "Message not found" };
  });
}

function togglePinMessage(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var messageId = String(data.messageId || "");
    var isGroup = Boolean(data.isGroup);

    if (!isGroup) {
      var sheet = getOrCreateSheet("Messages");
      var rows = sheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === messageId) {
          var s = String(rows[i][1]).toLowerCase();
          var r = String(rows[i][2]).toLowerCase();
          if (user !== s && user !== r) return { status: "error", message: "Unauthorized." };
          var nextState = !(rows[i][15] === true || rows[i][15] === "TRUE");
          sheet.getRange(i + 1, 16).setValue(nextState);
          bumpConversationTimestamp(s, r);
          return { status: "success", isPinned: nextState };
        }
      }
    } else {
      var gSheet = getOrCreateSheet("GroupMessages");
      var gRows = gSheet.getDataRange().getValues();
      for (var g = 1; g < gRows.length; g++) {
        if (gRows[g][0] === messageId) {
          var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
          var inGroup = members.some(function(m, idx) { return idx > 0 && m[0] === gRows[g][1] && String(m[1]).toLowerCase() === user; });
          if (!inGroup) return { status: "error", message: "Unauthorized." };
          var nextGState = !(gRows[g][10] === true || gRows[g][10] === "TRUE");
          gSheet.getRange(g + 1, 11).setValue(nextGState);
          bumpGroupTimestamp(gRows[g][1]);
          return { status: "success", isPinned: nextGState };
        }
      }
    }
    return { status: "error", message: "Message not found." };
  });
}

function toggleStarMessage(data) {
  return withScriptLock(function() {
    var user = requireSessionEmail(data.sessionToken);
    var messageId = String(data.messageId || "");
    var sheet = getOrCreateSheet("StarredMessages");
    var rows = sheet.getDataRange().getValues();

    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).toLowerCase() === user && rows[i][1] === messageId) {
        sheet.deleteRow(i + 1);
        return { status: "success", starred: false };
      }
    }
    sheet.appendRow([
      user,
      messageId,
      String(data.chatTarget || ""),
      Boolean(data.isGroup),
      String(data.textSnippet || "").slice(0, 200),
      new Date().toISOString()
    ]);
    return { status: "success", starred: true };
  });
}

function getStarredMessages(sessionToken) {
  var user = requireSessionEmail(sessionToken);
  var rows = getOrCreateSheet("StarredMessages").getDataRange().getValues();
  var items = [];
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase() === user) {
      items.push({
        messageId: rows[i][1],
        chatTarget: rows[i][2],
        isGroup: rows[i][3] === true || rows[i][3] === "TRUE",
        textSnippet: rows[i][4],
        timestamp: rows[i][5]
      });
    }
  }
  return { status: "success", items: items };
}

function markMessagesAsRead(data) {
  var currentUser = requireSessionEmail(data.sessionToken);
  var otherUser = (data.otherUserEmail || "").trim().toLowerCase();
  var sheet = getOrCreateSheet("Messages");
  var rows = sheet.getDataRange().getValues();
  var changed = false;

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][1].toString().toLowerCase() === otherUser && rows[i][2].toString().toLowerCase() === currentUser && !rows[i][8]) {
      sheet.getRange(i + 1, 9).setValue(true);
      changed = true;
    }
  }
  if (changed) bumpConversationTimestamp(currentUser, otherUser);
  return { status: "success" };
}

function setTypingStatus(data) {
  var user = requireSessionEmail(data.sessionToken);
  var partner = (data.partnerEmail || "").trim().toLowerCase();
  var isTyping = Boolean(data.isTyping);
  var cache = CacheService.getScriptCache();
  cache.put("typing_" + user + "_" + partner, isTyping ? "1" : "0", 15);
  return { status: "success" };
}

function getTypingStatus(sessionToken, partnerEmail) {
  var user = requireSessionEmail(sessionToken);
  var partner = (partnerEmail || "").trim().toLowerCase();
  var val = CacheService.getScriptCache().get("typing_" + partner + "_" + user);
  return { status: "success", isTyping: val === "1" };
}

function getRegisteredUsers(sessionToken) {
  var currentUser = requireSessionEmail(sessionToken);
  var userSheet = getOrCreateSheet("Users");
  var userRows = userSheet.getDataRange().getValues();
  var contactSheet = getOrCreateSheet("Contacts");
  var contactRows = contactSheet.getDataRange().getValues();
  var msgSheet = getOrCreateSheet("Messages");
  var msgRows = msgSheet.getDataRange().getValues();

  var contactMap = {};
  for (var j = 1; j < contactRows.length; j++) {
    if (contactRows[j][0].toString().toLowerCase() === currentUser) {
      contactMap[contactRows[j][1].toString().toLowerCase()] = {
        nickname: contactRows[j][2],
        isPinned: contactRows[j][3] === true || contactRows[j][3] === "TRUE",
        isBlocked: contactRows[j][4] === true || contactRows[j][4] === "TRUE",
        folder: contactRows[j][5] || "General"
      };
    }
  }

  var unreadCounts = {};
  for (var m = 1; m < msgRows.length; m++) {
    var recipient = msgRows[m][2].toString().toLowerCase();
    var sender = msgRows[m][1].toString().toLowerCase();
    if (recipient === currentUser && !msgRows[m][8] && !msgRows[m][10]) {
      unreadCounts[sender] = (unreadCounts[sender] || 0) + 1;
    }
  }

  var users = [];
  for (var i = 1; i < userRows.length; i++) {
    var email = userRows[i][0].toString().toLowerCase();
    if (email && email !== currentUser) {
      var cInfo = contactMap[email] || { nickname: "", isPinned: false, isBlocked: false, folder: "General" };
      users.push({
        email: email,
        displayName: userRows[i][1],
        avatarUrl: userRows[i][4] || "",
        bio: userRows[i][5] || "Available",
        nickname: cInfo.nickname,
        effectiveName: cInfo.nickname !== "" ? cInfo.nickname : userRows[i][1],
        isPinned: cInfo.isPinned,
        isBlocked: cInfo.isBlocked,
        folder: cInfo.folder,
        unreadCount: unreadCounts[email] || 0,
        lastActive: userRows[i][7],
        isOnline: userRows[i][7] && (Date.now() - new Date(userRows[i][7]).getTime() < 120000)
      });
    }
  }
  return { status: "success", users: users };
}

function getConversation(sessionToken, userB, clientLastSync, limit, beforeTimestamp) {
  var emailA = requireSessionEmail(sessionToken);
  var emailB = (userB || "").trim().toLowerCase();
  limit = Math.min(Math.max(Number(limit) || 40, 10), 100);
  var isPaginating = Boolean(beforeTimestamp);

  var cacheKey = getConversationCacheKey(emailA, emailB);
  var currentSync = CacheService.getScriptCache().get(cacheKey);
  if (!currentSync) currentSync = bumpConversationTimestamp(emailA, emailB);
  if (!isPaginating && clientLastSync && String(clientLastSync) === String(currentSync)) {
    return { status: "unchanged", lastSync: currentSync };
  }

  var sheet = getOrCreateSheet("Messages");
  var rows = sheet.getDataRange().getValues();
  var beforeMs = isPaginating ? new Date(beforeTimestamp).getTime() : Infinity;
  var thread = [];
  var pinnedMessage = null;
  var hasMore = false;
  var now = Date.now();

  for (var i = rows.length - 1; i >= 1; i--) {
    var sender = String(rows[i][1]).toLowerCase();
    var recipient = String(rows[i][2]).toLowerCase();
    if (!((sender === emailA && recipient === emailB) || (sender === emailB && recipient === emailA))) continue;
    var expiresAt = rows[i][12];
    if (expiresAt && new Date(expiresAt).getTime() <= now) continue;

    var isDeleted = rows[i][10] === true || rows[i][10] === "TRUE";
    var isPinned = rows[i][15] === true || rows[i][15] === "TRUE";
    var msgObj = {
      messageId: rows[i][0],
      senderEmail: sender,
      recipientEmail: recipient,
      text: rows[i][3],
      mediaUrl: rows[i][4],
      pollData: rows[i][5],
      scheduledFor: rows[i][6],
      timestamp: rows[i][7],
      isRead: rows[i][8],
      isEdited: rows[i][9],
      isDeleted: isDeleted,
      reaction: rows[i][11],
      expiresAt: expiresAt || "",
      replyTo: rows[i][13] || "",
      forwardedFrom: rows[i][14] || "",
      isPinned: isPinned
    };

    if (isPinned && !isDeleted && !pinnedMessage) pinnedMessage = msgObj;

    var msgMs = new Date(rows[i][7]).getTime();
    if (msgMs >= beforeMs) continue;

    if (thread.length < limit) {
      thread.push(msgObj);
    } else {
      hasMore = true;
      if (pinnedMessage || isPaginating) break;
    }
  }

  thread.reverse();
  return { status: "success", messages: thread, hasMore: hasMore, pinnedMessage: pinnedMessage, lastSync: currentSync };
}

function exportChatTranscript(sessionToken, targetId, isGroup) {
  var conv = isGroup ? getGroupConversation(sessionToken, targetId, "", 100) : getConversation(sessionToken, targetId, "", 100);
  if (conv.status !== "success") return conv;
  var text = "=== ECHAT TRANSCRIPT EXPORT ===\n\n";
  conv.messages.forEach(function(m) {
    if (!m.isDeleted) {
      text += "[" + m.timestamp + "] " + m.senderEmail + ": " + m.text + "\n";
    }
  });
  return { status: "success", transcript: text };
}

function setTyping(data) { return setTypingStatus(data); }
function getTyping(token, partnerEmail) { return getTypingStatus(token, partnerEmail); }
function exportTranscript(token, targetId, isGroup) { return exportChatTranscript(token, targetId, isGroup); }

function ensureContactRow(sheet, owner, contact) {
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString().toLowerCase() === owner && rows[i][1].toString().toLowerCase() === contact) {
      return i + 1;
    }
  }
  sheet.appendRow([owner, contact, "", false, false, "General", new Date().toISOString()]);
  return sheet.getLastRow();
}

function setContactNickname(data) {
  var owner = requireSessionEmail(data.sessionToken);
  var contact = (data.contactEmail || "").trim().toLowerCase();
  var nickname = (data.nickname || "").toString().trim().slice(0, 60);
  var sheet = getOrCreateSheet("Contacts");
  var rowNum = ensureContactRow(sheet, owner, contact);
  sheet.getRange(rowNum, 3).setValue(nickname);
  sheet.getRange(rowNum, 7).setValue(new Date().toISOString());
  return { status: "success", nickname: nickname };
}

function togglePin(data) {
  var owner = requireSessionEmail(data.sessionToken);
  var contact = (data.contactEmail || "").trim().toLowerCase();
  var pinned = data.isPinned === true;
  var sheet = getOrCreateSheet("Contacts");
  var rowNum = ensureContactRow(sheet, owner, contact);
  sheet.getRange(rowNum, 4).setValue(pinned);
  sheet.getRange(rowNum, 7).setValue(new Date().toISOString());
  return { status: "success", isPinned: pinned };
}

function toggleBlock(data) {
  var owner = requireSessionEmail(data.sessionToken);
  var contact = (data.contactEmail || "").trim().toLowerCase();
  var blocked = data.isBlocked === true;
  var sheet = getOrCreateSheet("Contacts");
  var rowNum = ensureContactRow(sheet, owner, contact);
  sheet.getRange(rowNum, 5).setValue(blocked);
  sheet.getRange(rowNum, 7).setValue(new Date().toISOString());
  return { status: "success", isBlocked: blocked };
}

function createGroup(data) {
  return withScriptLock(function() {
    var owner = requireSessionEmail(data.sessionToken);
    var name = String(data.name || "").trim().slice(0, 60);
    var members = Array.isArray(data.members) ? data.members : [];
    if (!name) return { status: "error", message: "Group name is required." };

    var users = getOrCreateSheet("Users").getDataRange().getValues();
    var known = {};
    users.slice(1).forEach(function(r) { known[String(r[0]).toLowerCase()] = true; });
    if (members.length > 49) return { status: "error", message: "A group can have at most 50 members including its creator." };

    var groupId = Utilities.getUuid();
    getOrCreateSheet("Groups").appendRow([groupId, name, String(data.description || "").slice(0, 200), owner, new Date().toISOString()]);
    var memberSheet = getOrCreateSheet("GroupMembers");
    var unique = {};
    [owner].concat(members).forEach(function(email) {
      email = String(email || "").trim().toLowerCase();
      if (!email || unique[email] || !known[email]) return;
      unique[email] = true;
      memberSheet.appendRow([groupId, email, email === owner ? "ADMIN" : "MEMBER", new Date().toISOString()]);
    });
    return { status: "success", groupId: groupId, name: name };
  });
}

function getGroupsForUser(sessionToken) {
  var email = requireSessionEmail(sessionToken);
  var groups = getOrCreateSheet("Groups").getDataRange().getValues();
  var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
  var groupMap = {};
  for (var g = 1; g < groups.length; g++) {
    groupMap[groups[g][0]] = { groupId: groups[g][0], name: groups[g][1], description: groups[g][2] };
  }
  var result = [];
  for (var i = 1; i < members.length; i++) {
    if (String(members[i][1]).toLowerCase() === email && groupMap[members[i][0]]) {
      var grp = groupMap[members[i][0]];
      result.push({ groupId: grp.groupId, name: grp.name, description: grp.description, role: members[i][2] });
    }
  }
  return { status: "success", groups: result };
}

function getGroupMembers(sessionToken, groupId) {
  var email = requireSessionEmail(sessionToken);
  var rows = getOrCreateSheet("GroupMembers").getDataRange().getValues();
  var members = [];
  var isMember = false;
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === groupId) {
      var mEmail = String(rows[i][1]).toLowerCase();
      if (mEmail === email) isMember = true;
      members.push({ email: mEmail, role: rows[i][2] });
    }
  }
  if (!isMember) return { status: "error", message: "Not a member of this group." };
  return { status: "success", members: members };
}

function addGroupMember(data) {
  return withScriptLock(function() {
    var actor = requireSessionEmail(data.sessionToken);
    var groupId = String(data.groupId || "").trim();
    var targetEmail = String(data.memberEmail || "").trim().toLowerCase();
    if (!groupId || !targetEmail) return { status: "error", message: "Group ID and member email are required." };

    var userRows = getOrCreateSheet("Users").getDataRange().getValues();
    var exists = userRows.some(function(r, i) { return i > 0 && String(r[0]).toLowerCase() === targetEmail; });
    if (!exists) return { status: "error", message: "User does not have an Echat account." };

    var sheet = getOrCreateSheet("GroupMembers");
    var rows = sheet.getDataRange().getValues();
    var isAdmin = false;
    var count = 0;
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] !== groupId) continue;
      count++;
      var m = String(rows[i][1]).toLowerCase();
      if (m === actor && rows[i][2] === "ADMIN") isAdmin = true;
      if (m === targetEmail) return { status: "error", message: "User is already in this group." };
    }
    if (!isAdmin) return { status: "error", message: "Only group admins can add members." };
    if (count >= 50) return { status: "error", message: "Group is at the 50-member limit." };

    sheet.appendRow([groupId, targetEmail, "MEMBER", new Date().toISOString()]);
    return { status: "success" };
  });
}

function removeGroupMember(data) {
  return withScriptLock(function() {
    var actor = requireSessionEmail(data.sessionToken);
    var groupId = String(data.groupId || "").trim();
    var targetEmail = String(data.memberEmail || "").trim().toLowerCase();

    var sheet = getOrCreateSheet("GroupMembers");
    var rows = sheet.getDataRange().getValues();
    var isAdmin = false;
    var targetRow = -1;
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] !== groupId) continue;
      var m = String(rows[i][1]).toLowerCase();
      if (m === actor && rows[i][2] === "ADMIN") isAdmin = true;
      if (m === targetEmail) targetRow = i + 1;
    }
    if (targetRow === -1) return { status: "error", message: "Member not found." };
    if (!isAdmin && actor !== targetEmail) return { status: "error", message: "Only group admins can remove other members." };

    sheet.deleteRow(targetRow);
    return { status: "success" };
  });
}

function sendGroupMessage(data) {
  return withScriptLock(function() {
    var sender = requireSessionEmail(data.sessionToken);
    var groupId = String(data.groupId || "");
    var text = String(data.text || "").slice(0, 5000);
    if (!groupId || (!text && !data.mediaUrl)) return { status: "error", message: "Message content is required." };

    var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
    var allowed = members.some(function(r, i) { return i > 0 && r[0] === groupId && String(r[1]).toLowerCase() === sender; });
    if (!allowed) return { status: "error", message: "You are not a member of this group." };

    var id = Utilities.getUuid();
    getOrCreateSheet("GroupMessages").appendRow([id, groupId, sender, text, data.mediaUrl || "", new Date().toISOString(), data.replyTo || "", "", false, false, false]);
    var syncTs = bumpGroupTimestamp(groupId);
    return { status: "success", messageId: id, lastSync: syncTs };
  });
}

function getGroupConversation(sessionToken, groupId, clientLastSync, limit, beforeTimestamp) {
  var email = requireSessionEmail(sessionToken);
  var members = getOrCreateSheet("GroupMembers").getDataRange().getValues();
  var allowed = members.some(function(r, i) { return i > 0 && r[0] === groupId && String(r[1]).toLowerCase() === email; });
  if (!allowed) return { status: "error", message: "You are not a member of this group." };

  limit = Math.min(Math.max(Number(limit) || 40, 10), 100);
  var isPaginating = Boolean(beforeTimestamp);
  var cacheKey = "grp_ts_" + groupId;
  var currentSync = CacheService.getScriptCache().get(cacheKey);
  if (!currentSync) currentSync = bumpGroupTimestamp(groupId);
  if (!isPaginating && clientLastSync && String(clientLastSync) === String(currentSync)) {
    return { status: "unchanged", lastSync: currentSync };
  }

  var rows = getOrCreateSheet("GroupMessages").getDataRange().getValues();
  var beforeMs = isPaginating ? new Date(beforeTimestamp).getTime() : Infinity;
  var messages = [];
  var pinnedMessage = null;
  var hasMore = false;

  for (var i = rows.length - 1; i >= 1; i--) {
    if (rows[i][1] !== groupId) continue;
    var isDeleted = rows[i][8] === true || rows[i][8] === "TRUE";
    if (isDeleted) continue;
    var isPinned = rows[i][10] === true || rows[i][10] === "TRUE";

    var msgObj = {
      messageId: rows[i][0],
      groupId: rows[i][1],
      senderEmail: rows[i][2],
      text: rows[i][3],
      mediaUrl: rows[i][4],
      timestamp: rows[i][5],
      replyTo: rows[i][6],
      reaction: rows[i][7],
      isEdited: rows[i][9] === true || rows[i][9] === "TRUE",
      isPinned: isPinned
    };

    if (isPinned && !pinnedMessage) pinnedMessage = msgObj;

    var msgMs = new Date(rows[i][5]).getTime();
    if (msgMs >= beforeMs) continue;

    if (messages.length < limit) {
      messages.push(msgObj);
    } else {
      hasMore = true;
      if (pinnedMessage || isPaginating) break;
    }
  }

  messages.reverse();
  return { status: "success", messages: messages, hasMore: hasMore, pinnedMessage: pinnedMessage, lastSync: currentSync };
}

function reportUser(data) {
  var reporter = requireSessionEmail(data.sessionToken);
  var reported = String(data.reportedEmail || "").trim().toLowerCase();
  var reason = String(data.reason || "").trim().slice(0, 80);
  if (!reported || reporter === reported || !reason) return { status: "error", message: "Choose a reason for the report." };
  getOrCreateSheet("Reports").appendRow([Utilities.getUuid(), reporter, reported, reason, String(data.details || "").slice(0, 1000), "OPEN", new Date().toISOString()]);
  return { status: "success", message: "Report submitted for review." };
}

function getCallHistory(sessionToken) {
  var email = requireSessionEmail(sessionToken);
  var rows = getOrCreateSheet("CallHistory").getDataRange().getValues();
  var calls = [];
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1]).toLowerCase() === email || String(rows[i][2]).toLowerCase() === email) {
      calls.push({
        callId: rows[i][0],
        callerEmail: rows[i][1],
        recipientEmail: rows[i][2],
        callType: rows[i][3],
        startedAt: rows[i][4],
        endedAt: rows[i][5],
        status: rows[i][6]
      });
    }
  }
  return { status: "success", calls: calls.slice(0, 50) };
}

function heartbeat(sessionToken) {
  var email = requireSessionEmail(sessionToken);
  var sheet = getOrCreateSheet("Users");
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === email) {
      sheet.getRange(i + 1, 8).setValue(new Date().toISOString());
      return { status: "success" };
    }
  }
  return { status: "error", message: "User not found." };
}

function getAdminDashboard(sessionToken) {
  var email = requireSessionEmail(sessionToken);
  if (getAdminEmails().indexOf(email) === -1) {
    return { status: "error", message: "Administrator access is not configured for this account." };
  }
  var users = getOrCreateSheet("Users").getDataRange().getValues();
  var messages = getOrCreateSheet("Messages").getDataRange().getValues();
  var reports = getOrCreateSheet("Reports").getDataRange().getValues();
  return {
    status: "success",
    users: Math.max(0, users.length - 1),
    messages: Math.max(0, messages.length - 1),
    openReports: reports.slice(1).filter(function(r) { return r[5] === "OPEN"; }).length
  };
}

function updateProfile(data) {
  return withScriptLock(function() {
    data = data || {};
    var email = requireSessionEmail(data.sessionToken);
    var sheet = getOrCreateSheet("Users");
    var rows = sheet.getDataRange().getValues();

    var hasAvatar = Object.prototype.hasOwnProperty.call(data, "avatarUrl");
    var avatar = hasAvatar ? String(data.avatarUrl == null ? "" : data.avatarUrl) : null;

    // Google Sheets cells have a 50,000-character limit. Keep a safety margin.
    if (hasAvatar && avatar.length > 48000) {
      return { status: "error", message: "Profile picture is too large. Please choose another image or reduce its size." };
    }

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim().toLowerCase() === email) {
        var savedName = rows[i][1];
        var savedBio = rows[i][5] || "Available";
        var savedAvatar = rows[i][4] || "";

        if (data.displayName !== undefined) {
          savedName = String(data.displayName || "").trim().slice(0, 60);
          if (!savedName) return { status: "error", message: "Display name cannot be empty." };
          sheet.getRange(i + 1, 2).setValue(savedName);
        }
        if (data.bio !== undefined) {
          savedBio = String(data.bio == null ? "" : data.bio).slice(0, 160);
          sheet.getRange(i + 1, 6).setValue(savedBio);
        }
        if (hasAvatar) {
          savedAvatar = avatar;
          sheet.getRange(i + 1, 5).setValue(savedAvatar);
        }

        SpreadsheetApp.flush();
        return {
          status: "success",
          user: {
            email: email,
            displayName: savedName,
            avatarUrl: savedAvatar,
            bio: savedBio
          }
        };
      }
    }
    return { status: "error", message: "User not found." };
  });
}

function authorizeEchatServices() {
  var spreadsheetName = SpreadsheetApp.getActiveSpreadsheet().getName();
  var driveFolderName = DriveApp.getRootFolder().getName();
  var mailQuota = MailApp.getRemainingDailyQuota();

  // Request the UrlFetchApp permission needed to verify Google ID tokens.
  // An intentionally invalid token returns an HTTP error, which is expected;
  // muteHttpExceptions keeps this authorization check from interrupting setup.
  UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=chat-e-setup-check", {
    method: "get",
    muteHttpExceptions: true
  });

  return {
    status: "success",
    spreadsheet: spreadsheetName,
    drive: driveFolderName,
    remainingMailRecipients: mailQuota
  };
}


// Select this function in the Apps Script Run dropdown for first-time backend setup.
// It creates/repairs the required sheets and requests the permissions used by Echat Pro.
function runEchatBackendSetup() {
  try {
    var sheetNames = [
      "Users", "Contacts", "Messages", "Typing", "Calls", "Groups",
      "GroupMembers", "GroupMessages", "StarredMessages", "Reports",
      "OTP", "CallHistory", "Sessions"
    ];

    sheetNames.forEach(function(name) {
      getOrCreateSheet(name);
    });

    var authorization = authorizeEchatServices();
    var triggerResult = installEchatMaintenanceTriggers();

    return {
      status: "success",
      message: "Chat-E backend setup completed. Required sheets are ready and backend permissions were checked.",
      spreadsheet: authorization.spreadsheet,
      drive: authorization.drive,
      remainingMailRecipients: authorization.remainingMailRecipients,
      maintenance: triggerResult.message
    };
  } catch (err) {
    return {
      status: "error",
      message: "Backend setup failed: " + (err && err.message ? err.message : err)
    };
  }
}

function installEchatMaintenanceTriggers() {
  var existing = ScriptApp.getProjectTriggers();
  existing.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === "cleanupExpiredMessages") ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger("cleanupExpiredMessages").timeBased().everyHours(1).create();
  return { status: "success", message: "Hourly disappearing-message cleanup trigger installed." };
}

function cleanupExpiredMessages() {
  var sheet = getOrCreateSheet("Messages");
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (rows[i][12] && new Date(rows[i][12]).getTime() <= Date.now()) sheet.deleteRow(i + 1);
  }
  return { status: "success" };
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
