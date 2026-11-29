function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      service: "Sabay Ta Lumina Market Hub API",
      message: "Web App is live and ready for POST requests."
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);

  // 1. Handle Consumer / Supplier Login & Registration first
  if (data.action === "login" || data.action === "register") {
    const authResult = handleUserAuth(data);
    return ContentService
      .createTextOutput(JSON.stringify(authResult))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 2. Keep all your existing order, supplier listing, Drive photo, and Telegram code below this line:
  // ...
}

function hashPin(pin) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pin).trim());
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function getOrCreateUsersSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Users");
  if (!sheet) {
    sheet = ss.insertSheet("Users");
    sheet.appendRow(["UserID", "Role", "FullName", "Mobile", "BlockLot", "PinHash", "Status", "CreatedAt"]);
  }
  return sheet;
}

function normalizeMobile(mobile) {
  return String(mobile || "").replace(/\D/g, "");
}

function handleUserAuth(data) {
  const sheet = getOrCreateUsersSheet();
  const rows = sheet.getDataRange().getValues();
  const action = data.action; // "register" or "login"
  const role = data.role === "Supplier" ? "Supplier" : "Consumer";
  const prefix = role === "Supplier" ? "SUP-" : "CON-";
  const mobile = normalizeMobile(data.mobile);
  const pinHash = hashPin(data.pin);

  if (!mobile || !data.pin) {
    return { ok: false, error: "Mobile number and 4-digit PIN are required." };
  }

  // Search existing rows for matching Mobile + Role
  let existingRow = null;
  let roleCount = 0;

  for (let i = 1; i < rows.length; i++) {
    const rowId = String(rows[i][0] || "");
    const rowRole = String(rows[i][1] || "");
    const rowMobile = normalizeMobile(rows[i][3]);

    if (rowId.startsWith(prefix)) roleCount++;
    if (rowMobile === mobile && rowRole === role) {
      existingRow = rows[i];
    }
  }

  if (action === "login") {
    if (!existingRow) {
      return { ok: false, error: `No ${role} account found for this number. Please register first.` };
    }
    if (existingRow[5] !== pinHash) {
      return { ok: false, error: "Incorrect 4-digit PIN." };
    }
    if (String(existingRow[6]).toLowerCase() === "blocked") {
      return { ok: false, error: "Account is suspended. Contact Lumina Admin." };
    }
    return {
      ok: true,
      user: {
        userId: existingRow[0],
        role: existingRow[1],
        name: existingRow[2],
        mobile: existingRow[3],
        blockLot: existingRow[4]
      }
    };
  }

  if (action === "register") {
    if (existingRow) {
      return { ok: false, error: `This mobile number is already registered as a ${role} (${existingRow[0]}). Please Sign In.` };
    }
    const newId = prefix + String(1001 + roleCount);
    const createdAt = new Date().toISOString();
    sheet.appendRow([
      newId,
      role,
      data.name.trim(),
      data.mobile.trim(),
      data.blockLot.trim(),
      pinHash,
      "Active",
      createdAt
    ]);

    return {
      ok: true,
      user: {
        userId: newId,
        role: role,
        name: data.name.trim(),
        mobile: data.mobile.trim(),
        blockLot: data.blockLot.trim()
      }
    };
  }

  return { ok: false, error: "Invalid auth action." };
}
