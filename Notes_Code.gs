/**
 * EXAM MATTERS — FOOD SAFETY OFFICER (FSO) DIGITAL STUDY PORTAL
 * Backend Server Script (Google Apps Script)
 */

const DRIVE_FOLDER_ID = "1MrkVrLYDNR2xaPKvCh-5Ro0TB5-XnUZj";
const FREE_PREVIEW_PAGES = 4;
const COURSE_PRICE = 299;
const ADMIN_WHATSAPP = "919979198228";

function getDbSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Spreadsheet not bound. Please attach this script to a Google Sheet.");
  return ss;
}

function setupSheets() {
  const ss = getDbSpreadsheet();

  let proSheet = ss.getSheetByName("FSO_Pro_Codes");
  if (!proSheet) {
    proSheet = ss.insertSheet("FSO_Pro_Codes");
    proSheet.appendRow([
      "Timestamp", "Student_Name", "Mobile_Number", "Pro_Code",
      "Status", "Device_ID", "Amount_Paid", "Notes"
    ]);
    proSheet.getRange("A1:H1").setFontWeight("bold").setBackground("#1f2937").setFontColor("#ffffff");
    proSheet.setFrozenRows(1);
  }

  let progSheet = ss.getSheetByName("FSO_User_Progress");
  if (!progSheet) {
    progSheet = ss.insertSheet("FSO_User_Progress");
    progSheet.appendRow([
      "Mobile_Number", "Book_Code", "Book_Title", "Last_Page",
      "Total_Pages", "Bookmarks_JSON", "Updated_At"
    ]);
    progSheet.getRange("A1:G1").setFontWeight("bold").setBackground("#1f2937").setFontColor("#ffffff");
    progSheet.setFrozenRows(1);
  }
}

function generateUniqueProCode(proSheet) {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const existing = proSheet.getLastRow() > 1
    ? proSheet.getRange(2, 4, proSheet.getLastRow() - 1, 1).getDisplayValues().flat()
    : [];
  let code = "";
  do {
    code = "";
    for (let i = 0; i < 8; i++) {
      code += chars.charAt(Math.floor(Math.random() * chars.length));
    }
  } while (existing.indexOf(code) !== -1);
  return code;
}

function getCatalogInternal() {
  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const files = folder.getFilesByType(MimeType.PDF);
  const list = [];
  while (files.hasNext()) {
    const f = files.next();
    list.push({
      driveId: f.getId(),
      name: f.getName().replace(/\.pdf$/i, ""),
      sizeMB: (f.getSize() / (1024 * 1024)).toFixed(1),
      updated: Utilities.formatDate(f.getLastUpdated(), "Asia/Kolkata", "dd MMM yyyy")
    });
  }
  list.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));

  return list.map((item, idx) => ({
    bookCode: "UNIT-" + String(idx + 1).padStart(2, "0"),
    driveId: item.driveId,
    title: item.name,
    sizeMB: item.sizeMB,
    updated: item.updated
  }));
}

function verifyProAccess(mobile, proCode, deviceId) {
  if (!mobile || !proCode) {
    return { isPro: false, status: "FREE", message: "Free Preview Mode" };
  }
  const ss = getDbSpreadsheet();
  const sheet = ss.getSheetByName("FSO_Pro_Codes");
  if (!sheet || sheet.getLastRow() < 2) {
    return { isPro: false, status: "INVALID", message: "Invalid Pro Code or Mobile Number." };
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getDisplayValues();
  const cleanMob = String(mobile).replace(/\D/g, "").slice(-10);
  const cleanCode = String(proCode).trim().toUpperCase();

  for (let i = 0; i < data.length; i++) {
    const rowMob = String(data[i][2]).replace(/\D/g, "").slice(-10);
    const rowCode = String(data[i][3]).trim().toUpperCase();
    const rowStatus = String(data[i][4]).trim().toUpperCase();
    const rowDevice = String(data[i][5]).trim();

    if (rowMob === cleanMob && rowCode === cleanCode) {
      if (rowStatus !== "APPROVED") {
        return {
          isPro: false,
          status: rowStatus || "PENDING",
          studentName: data[i][1],
          message: "તમારું એક્ટિવેશન હજુ PENDING છે. ₹299 પેમેન્ટ વેરિફાય થતાં જ બધા યુનિટ ખુલી જશે."
        };
      }
      if (!rowDevice) {
        sheet.getRange(i + 2, 6).setValue(deviceId);
      } else if (rowDevice !== deviceId) {
        return {
          isPro: false,
          status: "DEVICE_LOCKED",
          message: "આ Pro Code બીજા મોબાઇલ/બ્રાઉઝરમાં એક્ટિવ છે. એક કોડ માત્ર 1 જ ડિવાઇસમાં ચાલશે."
        };
      }
      return {
        isPro: true,
        status: "APPROVED",
        studentName: data[i][1],
        mobile: cleanMob,
        proCode: cleanCode
      };
    }
  }
  return { isPro: false, status: "INVALID", message: "મોબાઇલ નંબર અથવા Pro Code ખોટો છે." };
}

function getUserProgressMap(mobile) {
  if (!mobile) return {};
  const cleanMob = String(mobile).replace(/\D/g, "").slice(-10);
  const ss = getDbSpreadsheet();
  const sheet = ss.getSheetByName("FSO_User_Progress");
  if (!sheet || sheet.getLastRow() < 2) return {};

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getDisplayValues();
  const map = {};
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).replace(/\D/g, "").slice(-10) === cleanMob) {
      let bms = [];
      try { bms = JSON.parse(data[i][5] || "[]"); } catch (e) { bms = []; }
      map[data[i][1]] = {
        lastPage: parseInt(data[i][3], 10) || 1,
        totalPages: parseInt(data[i][4], 10) || 0,
        bookmarks: bms,
        updatedAt: data[i][6]
      };
    }
  }
  return map;
}

function extractSinglePageBase64(driveId, pageNumber, isPro) {
  const pageNum = parseInt(pageNumber, 10) || 1;
  if (pageNum < 1) throw new Error("Invalid page number");

  if (!isPro && pageNum > FREE_PREVIEW_PAGES) {
    return {
      locked: true,
      freeLimit: FREE_PREVIEW_PAGES,
      price: COURSE_PRICE,
      message: "પ્રથમ 4 પેજ ફ્રી પ્રિવ્યૂ પૂર્ણ થયા છે."
    };
  }

  const file = DriveApp.getFileById(driveId);
  const bytes = file.getBlob().getBytes();
  return slicePdfPageSync(bytes, pageNum, isPro);
}

function slicePdfPageSync(pdfBytes, targetPageNum, isPro) {
  let raw = "";
  const len = pdfBytes.length;
  const chunk = 32768;
  for (let i = 0; i < len; i += chunk) {
    const sub = pdfBytes.slice(i, Math.min(i + chunk, len));
    raw += String.fromCharCode.apply(null, sub.map(b => (b < 0 ? b + 256 : b)));
  }

  const objRegex = /(\d+)\s+(\d+)\s+obj\b/g;
  const objects = {};
  let match;
  const positions = [];
  while ((match = objRegex.exec(raw)) !== null) {
    positions.push({
      id: parseInt(match[1], 10),
      gen: parseInt(match[2], 10),
      start: match.index,
      bodyStart: match.index + match[0].length
    });
  }
  for (let i = 0; i < positions.length; i++) {
    const endIdx = raw.indexOf("endobj", positions[i].bodyStart);
    if (endIdx !== -1) {
      objects[positions[i].id] = raw.substring(positions[i].bodyStart, endIdx);
    }
  }

  let rootId = null;
  const trailerMatch = raw.match(/\/Root\s+(\d+)\s+\d+\s+R/);
  if (trailerMatch) {
    rootId = parseInt(trailerMatch[1], 10);
  } else {
    for (const id in objects) {
      if (/\/Type\s*\/Catalog\b/.test(objects[id])) {
        rootId = parseInt(id, 10);
        break;
      }
    }
  }

  const pageIds = [];
  function collectPages(nodeId) {
    const body = objects[nodeId];
    if (!body) return;
    if (/\/Type\s*\/Pages\b/.test(body)) {
      const kidsMatch = body.match(/\/Kids\s*\[([^\]]+)\]/);
      if (kidsMatch) {
        const refRegex = /(\d+)\s+\d+\s+R/g;
        let rm;
        while ((rm = refRegex.exec(kidsMatch[1])) !== null) {
          collectPages(parseInt(rm[1], 10));
        }
      }
    } else if (/\/Type\s*\/Page\b/.test(body)) {
      pageIds.push(nodeId);
    }
  }

  if (rootId && objects[rootId]) {
    const pagesRef = objects[rootId].match(/\/Pages\s+(\d+)\s+\d+\s+R/);
    if (pagesRef) collectPages(parseInt(pagesRef[1], 10));
  }

  if (pageIds.length === 0) {
    for (const id in objects) {
      if (/\/Type\s*\/Page\b/.test(objects[id]) && !/\/Type\s*\/Pages\b/.test(objects[id])) {
        pageIds.push(parseInt(id, 10));
      }
    }
  }

  const totalPages = pageIds.length;
  if (totalPages === 0) {
    throw new Error("Could not parse PDF pages. Please save PDF as standard PDF 1.4/1.5 format.");
  }
  if (targetPageNum > totalPages) {
    throw new Error("Page number exceeds total pages (" + totalPages + ")");
  }

  const chosenPageId = pageIds[targetPageNum - 1];

  let inheritedResources = "";
  let inheritedMediaBox = "";
  for (const id in objects) {
    if (/\/Type\s*\/Pages\b/.test(objects[id])) {
      if (!inheritedResources) {
        const resM = objects[id].match(/\/Resources\s*(\d+\s+\d+\s+R|<<[\s\S]*?>>)/);
        if (resM) inheritedResources = resM[0];
      }
      if (!inheritedMediaBox) {
        const mbM = objects[id].match(/\/MediaBox\s*\[[^\]]+\]/);
        if (mbM) inheritedMediaBox = mbM[0];
      }
    }
  }

  const neededIds = new Set();
  const queue = [chosenPageId];
  while (queue.length > 0) {
    const currId = queue.shift();
    if (neededIds.has(currId) || !objects[currId]) continue;
    neededIds.add(currId);

    let dictPart = objects[currId];
    const streamIdx = dictPart.indexOf("stream");
    if (streamIdx !== -1) dictPart = dictPart.substring(0, streamIdx);

    const refRe = /(\d+)\s+\d+\s+R/g;
    let m;
    while ((m = refRe.exec(dictPart)) !== null) {
      const refId = parseInt(m[1], 10);
      if (!neededIds.has(refId) && objects[refId]) {
        if (!/\/Type\s*\/Pages\b/.test(objects[refId])) {
          queue.push(refId);
        }
      }
    }
  }

  if (inheritedResources) {
    const refRe = /(\d+)\s+\d+\s+R/g;
    let m;
    while ((m = refRe.exec(inheritedResources)) !== null) {
      const refId = parseInt(m[1], 10);
      if (!neededIds.has(refId) && objects[refId]) {
        queue.push(refId);
      }
    }
    while (queue.length > 0) {
      const currId = queue.shift();
      if (neededIds.has(currId) || !objects[currId]) continue;
      neededIds.add(currId);
      let dictPart = objects[currId];
      const streamIdx = dictPart.indexOf("stream");
      if (streamIdx !== -1) dictPart = dictPart.substring(0, streamIdx);
      let m2;
      while ((m2 = refRe.exec(dictPart)) !== null) {
        const refId = parseInt(m2[1], 10);
        if (!neededIds.has(refId) && objects[refId] && !/\/Type\s*\/Pages\b/.test(objects[refId])) {
          queue.push(refId);
        }
      }
    }
  }

  const sortedIds = Array.from(neededIds).sort((a, b) => a - b);
  const maxExistingId = sortedIds[sortedIds.length - 1] || 1;
  const newCatalogId = maxExistingId + 1;
  const newPagesId = maxExistingId + 2;

  let out = "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n";
  const offsets = {};

  offsets[newCatalogId] = out.length;
  out += `${newCatalogId} 0 obj\n<< /Type /Catalog /Pages ${newPagesId} 0 R >>\nendobj\n`;

  offsets[newPagesId] = out.length;
  out += `${newPagesId} 0 obj\n<< /Type /Pages /Kids [ ${chosenPageId} 0 R ] /Count 1 >>\nendobj\n`;

  for (const id of sortedIds) {
    let body = objects[id];
    if (id === chosenPageId) {
      if (/\/Parent\s+\d+\s+\d+\s+R/.test(body)) {
        body = body.replace(/\/Parent\s+\d+\s+\d+\s+R/, `/Parent ${newPagesId} 0 R`);
      } else {
        body = body.replace("<<", `<< /Parent ${newPagesId} 0 R`);
      }
      if (!/\/Resources\b/.test(body) && inheritedResources) {
        body = body.replace("<<", `<< ${inheritedResources}`);
      }
      if (!/\/MediaBox\b/.test(body) && inheritedMediaBox) {
        body = body.replace("<<", `<< ${inheritedMediaBox}`);
      }
    }
    offsets[id] = out.length;
    out += `${id} 0 obj${body}endobj\n`;
  }

  const totalXrefCount = newPagesId + 1;
  const xrefStart = out.length;
  out += `xref\n0 ${totalXrefCount}\n`;
  out += "0000000000 65535 f \n";
  for (let i = 1; i < totalXrefCount; i++) {
    if (offsets[i] !== undefined) {
      out += String(offsets[i]).padStart(10, "0") + " 00000 n \n";
    } else {
      out += "0000000000 65535 f \n";
    }
  }
  out += `trailer\n<< /Size ${totalXrefCount} /Root ${newCatalogId} 0 R >>\nstartxref\n${xrefStart}\n%%EOF`;

  const outBytes = new Array(out.length);
  for (let i = 0; i < out.length; i++) {
    const code = out.charCodeAt(i) & 0xff;
    outBytes[i] = code > 127 ? code - 256 : code;
  }

  return {
    locked: false,
    pageNum: targetPageNum,
    totalPages: totalPages,
    freeLimit: FREE_PREVIEW_PAGES,
    isPro: isPro,
    pdfBase64: Utilities.base64Encode(outBytes)
  };
}

function doPost(e) {
  try {
    setupSheets();
    const body = JSON.parse(e.postData.contents || "{}");
    const action = body.action || "";

    if (action === "initPortal") {
      const access = verifyProAccess(body.mobile, body.proCode, body.deviceId);
      const catalog = getCatalogInternal().map(b => ({
        bookCode: b.bookCode,
        title: b.title,
        sizeMB: b.sizeMB,
        updated: b.updated
      }));
      const progress = getUserProgressMap(body.mobile);
      return jsonResponse({
        ok: true,
        access: access,
        catalog: catalog,
        progress: progress,
        freePreviewPages: FREE_PREVIEW_PAGES,
        price: COURSE_PRICE,
        whatsapp: ADMIN_WHATSAPP
      });
    }

    if (action === "registerPro") {
      const name = String(body.studentName || "").trim();
      const mobile = String(body.mobile || "").replace(/\D/g, "").slice(-10);
      const deviceId = String(body.deviceId || "").trim();
      if (!name || mobile.length !== 10) {
        return jsonResponse({ ok: false, message: "કૃપા કરીને સાચું નામ અને 10 અંકનો મોબાઇલ નંબર લખો." });
      }

      const ss = getDbSpreadsheet();
      const sheet = ss.getSheetByName("FSO_Pro_Codes");
      if (sheet.getLastRow() > 1) {
        const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getDisplayValues();
        for (let i = 0; i < rows.length; i++) {
          if (String(rows[i][2]).replace(/\D/g, "").slice(-10) === mobile) {
            return jsonResponse({
              ok: true,
              alreadyExists: true,
              studentName: rows[i][1],
              mobile: mobile,
              proCode: rows[i][3],
              status: rows[i][4]
            });
          }
        }
      }

      const newCode = generateUniqueProCode(sheet);
      const ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy HH:mm:ss");
      sheet.appendRow([ts, name, mobile, newCode, "PENDING", deviceId, COURSE_PRICE, "FSO Notes ₹299"]);
      return jsonResponse({
        ok: true,
        studentName: name,
        mobile: mobile,
        proCode: newCode,
        status: "PENDING"
      });
    }

    if (action === "getPage") {
      const bookCode = String(body.bookCode || "").trim();
      const pageNum = parseInt(body.pageNum, 10) || 1;
      const access = verifyProAccess(body.mobile, body.proCode, body.deviceId);
      const catalog = getCatalogInternal();
      const book = catalog.find(b => b.bookCode === bookCode);
      if (!book) {
        return jsonResponse({ ok: false, message: "આ મટિરિયલ મળ્યું નથી." });
      }

      const pageData = extractSinglePageBase64(book.driveId, pageNum, access.isPro);
      return jsonResponse({
        ok: true,
        bookTitle: book.title,
        access: access,
        pageData: pageData
      });
    }

    if (action === "saveProgress") {
      const mobile = String(body.mobile || "").replace(/\D/g, "").slice(-10);
      const bookCode = String(body.bookCode || "").trim();
      if (mobile.length !== 10 || !bookCode) {
        return jsonResponse({ ok: true, localOnly: true });
      }

      const ss = getDbSpreadsheet();
      const sheet = ss.getSheetByName("FSO_User_Progress");
      const ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy HH:mm");
      const lastPage = parseInt(body.lastPage, 10) || 1;
      const totalPages = parseInt(body.totalPages, 10) || 0;
      const bookmarksJson = JSON.stringify(body.bookmarks || []);

      if (sheet.getLastRow() > 1) {
        const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getDisplayValues();
        for (let i = 0; i < rows.length; i++) {
          if (String(rows[i][0]).replace(/\D/g, "").slice(-10) === mobile && rows[i][1] === bookCode) {
            sheet.getRange(i + 2, 3, 1, 5).setValues([[
              body.bookTitle || "", lastPage, totalPages, bookmarksJson, ts
            ]]);
            return jsonResponse({ ok: true, synced: true });
          }
        }
      }
      sheet.appendRow([mobile, bookCode, body.bookTitle || "", lastPage, totalPages, bookmarksJson, ts]);
      return jsonResponse({ ok: true, synced: true });
    }

    return jsonResponse({ ok: false, message: "Unknown action" });
  } catch (err) {
    return jsonResponse({ ok: false, message: err.message });
  }
}

function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({
    status: "Exam Matters FSO Study Portal API Active"
  })).setMimeType(ContentService.MimeType.JSON);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
