// 1. GOOGLE SHEET ID (LUMINA MARKET HUB)
const SHEET_ID = "1FP5tY-Cor2njIFu5LxuNKyLso3R05sCflX34ae5UBts";

function getDB() {
  return SHEET_ID && SHEET_ID !== "PASTE_YOUR_GOOGLE_SHEET_ID_HERE"
    ? SpreadsheetApp.openById(SHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ss = getDB();
    return jsonResponse({
      ok: true,
      service: "Sabay Ta Lumina Market Hub API",
      connectedSheet: ss ? ss.getName() : "ERROR: No Spreadsheet Connected! Set SHEET_ID.",
      message: "Web App is live and ready for POST requests."
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: "doGet failed: " + err.message
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    // Wait up to 15 seconds for any concurrent request to finish
    lock.waitLock(15000);

    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: "Empty POST payload." });
    }

    const data = JSON.parse(e.postData.contents);

    // 1. Handle Consumer / Supplier Login & Registration
    if (data.action === "login" || data.action === "register") {
      const authResult = handleUserAuth(data);
      return jsonResponse(authResult);
    }

    // 2. Handle Orders, Supplier Listings, Rides & Inquiries
    const ss = getDB();
    if (!ss) {
      return jsonResponse({ ok: false, error: "Spreadsheet not found. Verify SHEET_ID." });
    }

    const targetTab = String(data.module || "consumerForm").trim();
    let sheet = ss.getSheetByName(targetTab);

    if (!sheet) {
      sheet = ss.insertSheet(targetTab);
      sheet.appendRow([
        "Timestamp", "UserID", "Role", "CustomerName", "BlockLot",
        "Contact", "Items", "TotalAmount", "PaymentMethod", "Fulfillment", "Notes", "Status"
      ]);
    }

    const itemsSummary = Array.isArray(data.items)
      ? data.items.map(i => i.qty ? `${i.qty}x ${i.title} (${i.variant})` : `${i.title}: ${i.details || ""}`).join(" | ")
      : "";

    sheet.appendRow([
      data.timestamp || new Date().toISOString(),
      data.userId || "GUEST",
      data.role || "Buyer",
      data.customerName || "",
      data.blockLot || "",
      data.contact || "",
      itemsSummary,
      data.totalAmount || 0,
      data.paymentMethod || "",
      data.fulfillment || "Doorstep Delivery",
      data.notes || "",
      "New"
    ]);

    SpreadsheetApp.flush();

    return jsonResponse({
      ok: true,
      savedTo: targetTab,
      userId: data.userId || "GUEST"
    });

  } catch (err) {
    return jsonResponse({
      ok: false,
      error: "Server error: " + err.message
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (unlockErr) {}
  }
}

function hashPin(pin) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pin).trim());
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function getOrCreateUsersSheet() {
  const ss = getDB();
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
  try {
    const sheet = getOrCreateUsersSheet();
    const rows = sheet.getDataRange().getValues();
    const action = data.action;
    const role = data.role === "Supplier" ? "Supplier" : "Consumer";
    const prefix = role === "Supplier" ? "SUP-" : "CON-";
    const mobile = normalizeMobile(data.mobile);
    const pinHash = hashPin(data.pin);

    if (!mobile || !data.pin) {
      return { ok: false, error: "Mobile number and 4-digit PIN are required." };
    }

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
      if (!data.name || !data.blockLot) {
        return { ok: false, error: "Full name and Phase/Block/Lot are required." };
      }
      const newId = prefix + String(1001 + roleCount);
      const createdAt = new Date().toISOString();
      sheet.appendRow([
        newId,
        role,
        String(data.name).trim(),
        String(data.mobile).trim(),
        String(data.blockLot).trim(),
        pinHash,
        "Active",
        createdAt
      ]);

      SpreadsheetApp.flush();

      return {
        ok: true,
        user: {
          userId: newId,
          role: role,
          name: String(data.name).trim(),
          mobile: String(data.mobile).trim(),
          blockLot: String(data.blockLot).trim()
        }
      };
    }

    return { ok: false, error: "Invalid auth action." };
  } catch (err) {
    return { ok: false, error: "Auth error: " + err.message };
  }
}
