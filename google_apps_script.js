/**
 * TWS Study — Free 24/7 User Accounts & Activity Backend (Google Apps Script)
 * ---------------------------------------------------------------------------
 * 1. Open a new Google Sheet -> Extensions -> Apps Script
 * 2. Delete default code, paste this ENTIRE file, and click Save.
 * 3. Change ADMIN_SECRET below to your own secret word/PIN (keep it private!).
 * 4. Click Deploy -> New deployment -> Type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy the Web App URL (https://script.google.com/macros/s/.../exec)
 *    and paste it into TWS Study Admin Panel -> "👥 Users" tab.
 */

const ADMIN_SECRET = 'CHANGE_THIS_SECRET_1234';
const SHEET_NAME = 'Users';

const HEADERS = [
  'phone',
  'name',
  'passwordHash',
  'studentClass',
  'deviceId',
  'clicks',
  'appSeconds',
  'readSeconds',
  'viewedPdfs',
  'downloadedPdfs',
  'warnings',
  'banned',
  'banReason',
  'createdAt',
  'lastActive',
];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function hashPassword(phone, password) {
  const raw = 'TWS_SALT_V1::' + String(phone) + '::' + String(password);
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    raw,
    Utilities.Charset.UTF_8
  );
  return digest.map(function (b) {
    const v = b < 0 ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizePhoneKey(raw) {
  let d = String(raw || '').replace(/\D/g, '');
  if (d.length === 10 && d.charAt(0) === '1') {
    d = '0' + d;
  }
  return d;
}

function findRowByPhone(sh, phone) {
  const target = normalizePhoneKey(phone);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const phones = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < phones.length; i++) {
    if (normalizePhoneKey(phones[i][0]) === target) {
      return i + 2;
    }
  }
  return -1;
}

function rowToUserObject(row, includeSecrets) {
  const safeParseList = function (s) {
    try {
      const p = JSON.parse(s || '[]');
      return Array.isArray(p) ? p : [];
    } catch (_) {
      return [];
    }
  };
  const obj = {
    phone: normalizePhoneKey(row[0]),
    name: String(row[1] || ''),
    studentClass: String(row[3] || 'SSC'),
    deviceId: String(row[4] || ''),
    clicks: Number(row[5] || 0),
    appSeconds: Number(row[6] || 0),
    readSeconds: Number(row[7] || 0),
    viewedPdfs: safeParseList(row[8]),
    downloadedPdfs: safeParseList(row[9]),
    warnings: Number(row[10] || 0),
    banned: String(row[11]).toLowerCase() === 'true' || row[11] === true,
    banReason: String(row[12] || ''),
    createdAt: String(row[13] || ''),
    lastActive: String(row[14] || ''),
  };
  if (includeSecrets) {
    obj.passwordHash = String(row[2] || '');
  }
  return obj;
}

function mergeUnique(arrA, arrB) {
  const map = {};
  const out = [];
  (arrA || []).concat(arrB || []).forEach(function (item) {
    const key = String(item || '').trim();
    if (key && !map[key]) {
      map[key] = true;
      out.push(key);
    }
  });
  return out.slice(0, 200);
}

function nowIso() {
  return new Date().toISOString();
}

function doGet() {
  return jsonOut({ ok: true, service: 'TWS Study User API', time: nowIso() });
}

function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    const sh = getSheet();

    // --- 1. Student Register / Login (restores history if phone matches) ---
    if (action === 'auth') {
      const phone = normalizePhoneKey(body.phone);
      const name = String(body.name || '').trim();
      const password = String(body.password || '');
      const studentClass = String(body.studentClass || 'SSC').trim() || 'SSC';
      const deviceId = String(body.deviceId || '').trim();

      if (!/^\d{11}$/.test(phone)) {
        return jsonOut({ ok: false, error: 'সঠিক ১১ সংখ্যার ফোন নম্বর দিন।' });
      }
      if (password.length < 4) {
        return jsonOut({ ok: false, error: 'পাসওয়ার্ড কমপক্ষে ৪ অক্ষর বা সংখ্যার হতে হবে।' });
      }

      const passHash = hashPassword(phone, password);
      const rowIdx = findRowByPhone(sh, phone);
      const ts = nowIso();

      if (rowIdx > 0) {
        const row = sh.getRange(rowIdx, 1, 1, HEADERS.length).getValues()[0];
        const existingHash = String(row[2] || '');
        if (existingHash && existingHash !== passHash) {
          return jsonOut({
            ok: false,
            error: 'এই নম্বরটি আগে নিবন্ধিত আছে, কিন্তু পাসওয়ার্ড মেলেনি। পাসওয়ার্ড ভুলে গেলে "পাসওয়ার্ড ভুলে গেছেন?" বাটনে চাপুন।',
          });
        }
        row[0] = "'" + phone;
        if (name) row[1] = name;
        if (studentClass) row[3] = studentClass;
        if (deviceId) row[4] = deviceId;
        row[14] = ts;
        sh.getRange(rowIdx, 1, 1, HEADERS.length).setValues([row]);
        return jsonOut({
          ok: true,
          mode: 'login',
          user: rowToUserObject(row, false),
        });
      }

      if (!name) {
        return jsonOut({ ok: false, error: 'নতুন অ্যাকাউন্টের জন্য নাম লিখুন।' });
      }

      const newRow = [
        "'" + phone, name, passHash, studentClass, deviceId,
        0, 0, 0, '[]', '[]', 0, false, '', ts, ts,
      ];
      sh.appendRow(newRow);
      return jsonOut({
        ok: true,
        mode: 'register',
        user: rowToUserObject(newRow, false),
      });
    }

    // --- 2. Sync Student Activity & Auto-Ban ---
    if (action === 'sync') {
      const phone = normalizePhoneKey(body.phone);
      if (!/^\d{11}$/.test(phone)) {
        return jsonOut({ ok: false, error: 'Invalid phone' });
      }
      const rowIdx = findRowByPhone(sh, phone);
      if (rowIdx < 0) {
        return jsonOut({ ok: false, error: 'User not found' });
      }
      const row = sh.getRange(rowIdx, 1, 1, HEADERS.length).getValues()[0];
      row[0] = "'" + phone;
      if (body.name) row[1] = String(body.name).trim();
      if (body.studentClass) row[3] = String(body.studentClass).trim();
      if (body.deviceId) row[4] = String(body.deviceId).trim();

      row[5] = Math.max(Number(row[5] || 0), Number(body.clicks || 0));
      row[6] = Math.max(Number(row[6] || 0), Number(body.appSeconds || 0));
      row[7] = Math.max(Number(row[7] || 0), Number(body.readSeconds || 0));

      const curViewed = JSON.parse(String(row[8] || '[]') || '[]');
      const curDl = JSON.parse(String(row[9] || '[]') || '[]');
      row[8] = JSON.stringify(mergeUnique(curViewed, body.viewedPdfs || []));
      row[9] = JSON.stringify(mergeUnique(curDl, body.downloadedPdfs || []));

      const clientWarnings = Number(body.warnings || 0);
      const serverWarnings = Number(row[10] || 0);
      // If the app reports a new violation ban (and client warnings exceed server warnings),
      // mark the user banned in Google Sheets so Admin immediately sees it!
      if (body.autoBanned === true && clientWarnings > serverWarnings) {
        row[11] = true;
        row[12] = String(body.banReason || 'বারবার স্ক্রিনশট/নিয়ম ভঙ্গের কারণে অটো-ব্যান');
      }
      row[10] = Math.max(serverWarnings, clientWarnings);
      row[14] = nowIso();

      sh.getRange(rowIdx, 1, 1, HEADERS.length).setValues([row]);
      return jsonOut({
        ok: true,
        user: rowToUserObject(row, false),
      });
    }

    // --- 3. Admin: List All Users ---
    if (action === 'admin_list') {
      if (String(body.adminSecret || '') !== ADMIN_SECRET) {
        return jsonOut({ ok: false, error: 'ভুল Admin Secret Key।' });
      }
      const last = sh.getLastRow();
      if (last < 2) return jsonOut({ ok: true, users: [] });
      const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
      const users = rows
        .map(function (r) { return rowToUserObject(r, false); })
        .filter(function (u) { return u.phone; })
        .sort(function (a, b) {
          return String(b.lastActive).localeCompare(String(a.lastActive));
        });
      return jsonOut({ ok: true, users: users });
    }

    // --- 4. Admin: Ban / Unban User ---
    if (action === 'admin_set_ban') {
      if (String(body.adminSecret || '') !== ADMIN_SECRET) {
        return jsonOut({ ok: false, error: 'ভুল Admin Secret Key।' });
      }
      const phone = normalizePhoneKey(body.phone);
      const rowIdx = findRowByPhone(sh, phone);
      if (rowIdx < 0) return jsonOut({ ok: false, error: 'User পাওয়া যায়নি।' });
      const banned = body.banned === true;
      const reason = String(body.banReason || '').trim();
      sh.getRange(rowIdx, 12).setValue(banned);
      sh.getRange(rowIdx, 13).setValue(banned ? (reason || 'নিয়ম ভঙ্গের কারণে Ban') : '');
      if (!banned) {
        // Reset warning count when Admin explicitly unbans so the app lifts the local ban cleanly.
        sh.getRange(rowIdx, 11).setValue(0);
      }
      const row = sh.getRange(rowIdx, 1, 1, HEADERS.length).getValues()[0];
      return jsonOut({ ok: true, user: rowToUserObject(row, false) });
    }

    // --- 5. Admin: Reset Forgotten Password ---
    if (action === 'admin_reset_password') {
      if (String(body.adminSecret || '') !== ADMIN_SECRET) {
        return jsonOut({ ok: false, error: 'ভুল Admin Secret Key।' });
      }
      const phone = normalizePhoneKey(body.phone);
      const newPassword = String(body.newPassword || '');
      if (newPassword.length < 4) {
        return jsonOut({ ok: false, error: 'নতুন পাসওয়ার্ড কমপক্ষে ৪ অক্ষর বা সংখ্যার হতে হবে।' });
      }
      const rowIdx = findRowByPhone(sh, phone);
      if (rowIdx < 0) return jsonOut({ ok: false, error: 'User পাওয়া যায়নি।' });
      const newHash = hashPassword(phone, newPassword);
      sh.getRange(rowIdx, 3).setValue(newHash);
      const row = sh.getRange(rowIdx, 1, 1, HEADERS.length).getValues()[0];
      return jsonOut({ ok: true, user: rowToUserObject(row, false) });
    }

    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
