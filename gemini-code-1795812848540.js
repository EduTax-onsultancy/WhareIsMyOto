const ADMIN_PIN = "1234"; // আপনার পছন্দের ৪ সংখ্যার পিন এখানে বদলে নিতে পারেন

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName("Drivers")) {
    const s = ss.insertSheet("Drivers");
    s.appendRow(["id", "name", "autoNo", "photo"]);
  }
  if (!ss.getSheetByName("Trips")) {
    const s = ss.insertSheet("Trips");
    s.appendRow(["tripId", "driverId", "driverName", "autoNo", "photo", "dir", "startTime"]);
  }
  if (!ss.getSheetByName("Settings")) {
    const s = ss.insertSheet("Settings");
    s.appendRow(["key", "value"]);
    s.appendRow(["next_ula", "0"]);
    s.appendRow(["next_barasat", "0"]);
  }
  return ss;
}

function doGet(e) {
  const ss = setupSheets();
  const now = Date.now();

  // Drivers
  const dRows = ss.getSheetByName("Drivers").getDataRange().getValues();
  const drivers = [];
  for (let i = 1; i < dRows.length; i++) {
    if (dRows[i][0]) {
      drivers.push({ id: dRows[i][0], name: dRows[i][1], autoNo: dRows[i][2], photo: dRows[i][3] });
    }
  }

  // Active Trips (গত ৩৫ মিনিটের মধ্যে ছাড়া অটোগুলো)
  const tRows = ss.getSheetByName("Trips").getDataRange().getValues();
  const trips = [];
  for (let i = 1; i < tRows.length; i++) {
    const startTime = Number(tRows[i][6]);
    if (startTime && (now - startTime) < 35 * 60 * 1000) {
      trips.push({
        tripId: tRows[i][0],
        driverId: tRows[i][1],
        driverName: tRows[i][2],
        autoNo: tRows[i][3],
        photo: tRows[i][4],
        dir: tRows[i][5],
        startTime: startTime
      });
    }
  }

  // Next Auto Settings
  const sRows = ss.getSheetByName("Settings").getDataRange().getValues();
  const settings = { next_ula: 0, next_barasat: 0 };
  for (let i = 1; i < sRows.length; i++) {
    if (sRows[i][0] === "next_ula") settings.next_ula = Number(sRows[i][1]) || 0;
    if (sRows[i][0] === "next_barasat") settings.next_barasat = Number(sRows[i][1]) || 0;
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: "ok",
    serverTime: now,
    drivers: drivers,
    trips: trips,
    settings: settings
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = setupSheets();
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ status: "error", message: "Invalid JSON" });
  }

  if (String(data.pin) !== String(ADMIN_PIN)) {
    return jsonResponse({ status: "error", message: "ভুল পিন!" });
  }

  if (data.action === "verify_pin") {
    return jsonResponse({ status: "ok" });
  }

  // ১. অটো ছাড়া (Dispatch)
  if (data.action === "dispatch") {
    const tSheet = ss.getSheetByName("Trips");
    const now = Date.now();
    const rows = tSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (now - Number(rows[i][6]) > 40 * 60 * 1000) {
        tSheet.deleteRow(i + 1);
      }
    }
    tSheet.appendRow([
      "T" + now, data.driverId, data.driverName, data.autoNo, data.photo, data.dir, now
    ]);
    // অটো ছাড়লে অটোমেটিক পরের অটোর সময় ১০ মিনিট সেট হয়ে যাবে
    updateSetting(ss, data.dir === "ula" ? "next_ula" : "next_barasat", now + (10 * 60 * 1000));
    return jsonResponse({ status: "ok" });
  }

  // ২. পরের অটো ছাড়ার সময় সেট করা (2, 5, 8, 10, 12 মিনিট)
  if (data.action === "set_next") {
    const key = data.dir === "ula" ? "next_ula" : "next_barasat";
    const targetTime = Date.now() + (Number(data.minutes) * 60 * 1000);
    updateSetting(ss, key, targetTime);
    return jsonResponse({ status: "ok", targetTime: targetTime });
  }

  // ৩. নতুন ড্রাইভার অ্যাড করা
  if (data.action === "add_driver") {
    const dSheet = ss.getSheetByName("Drivers");
    dSheet.appendRow(["D" + Date.now(), data.name, data.autoNo, data.photo]);
    return jsonResponse({ status: "ok" });
  }

  // ৪. ড্রাইভার ডিলিট করা
  if (data.action === "delete_driver") {
    const dSheet = ss.getSheetByName("Drivers");
    const rows = dSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(data.driverId)) {
        dSheet.deleteRow(i + 1);
        break;
      }
    }
    return jsonResponse({ status: "ok" });
  }

  return jsonResponse({ status: "error", message: "Unknown action" });
}

function updateSetting(ss, key, value) {
  const sSheet = ss.getSheetByName("Settings");
  const rows = sSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      sSheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sSheet.appendRow([key, value]);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}