const SHEET_ID = "1NS4mHUb_pouzET4ugHOEjC-gI1L8WtcEyh9RwuuZ04g";
const DRIVE_FOLDER_ID = "1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp";
const TAB_EMIS = "EMIS";
const TAB_USER_DATA = "UserData";
const TAB_GAME_DATA = "GameData";
const TAB_MEDIA_LOGS = "MediaLogs";
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const MONTHS_LOWER = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
const ADMIN_SHORT_CODE = "5B15";
const MIN_LEVELS_PER_GAME = 8;
const DAYS_PER_LEVEL = 3;

const USER_HEADERS = [
  "Date", "Time", "ShortCode", "Stu_ID", "UserType", "Std", "Gender", "GenderSerial",
  "FirstName", "LastName", "StudentName", "DOB", "EmisId", "Cell", "Whatsapp",
  "Institution", "Place", "State", "Country", "PinCode", "GameCode"
];

const GAME_HEADERS = [
  "Date", "Time", "ShortCode", "StudentName", "GameCode", "ActivityCode", "Medium",
  "Level", "LevelTag", "DayLabel", "Day", "Score", "MaxScore", "ElapsedSeconds",
  "UsedTime", "Institution", "Whatsapp", "Stu_ID", "UserType", "Std", "Place",
  "State", "Country", "PinCode"
];

const MEDIA_HEADERS = [
  "Date", "Time", "ShortCode", "Stu_ID", "StudentName", "GameCode", "Level", "Day",
  "QuestionId", "Kind", "MediaType", "Medium", "Chance", "WordsText", "RawText",
  "FileName", "FileId", "ViewUrl", "PreviewUrl"
];

function getTodayDDMMMYY(d) {
  const dt = d || new Date();
  return String(dt.getDate()).padStart(2, "0") + MONTHS[dt.getMonth()] + String(dt.getFullYear()).slice(-2);
}

function getNowTimeHHMMSS(d) {
  const dt = d || new Date();
  return [dt.getHours(), dt.getMinutes(), dt.getSeconds()].map(n => String(n).padStart(2, "0")).join(":");
}

function normalizeMonthCase(ddmmmyy) {
  const s = String(ddmmmyy || "").trim();
  const m = s.match(/^(\d{2})([A-Za-z]{3})(\d{2})$/);
  if (!m) return s;
  const idx = MONTHS_LOWER.indexOf(m[2].toLowerCase());
  const mon = idx >= 0 ? MONTHS[idx] : (m[2].charAt(0).toUpperCase() + m[2].slice(1).toLowerCase());
  return `${m[1]}${mon}${m[3]}`;
}

function normalizeDobForMatch(val, tz) {
  const timeZone = tz || "Asia/Kolkata";
  if (val instanceof Date && !isNaN(val.getTime())) return Utilities.formatDate(val, timeZone, "dd/MM/yyyy");
  const s = String(val || "").trim();
  if (!s) return "";

  let m = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if (m) return `${String(m[1]).padStart(2, "0")}/${String(m[2]).padStart(2, "0")}/${m[3]}`;

  m = s.match(/^(\d{1,2})[\/\-\s\.]([A-Za-z]{3,})[\/\-\s\.](\d{4})$/);
  if (m) {
    const idx = MONTHS_LOWER.indexOf(m[2].slice(0, 3).toLowerCase());
    if (idx >= 0) return `${String(m[1]).padStart(2, "0")}/${String(idx + 1).padStart(2, "0")}/${m[3]}`;
  }

  m = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
  if (m) return `${String(m[3]).padStart(2, "0")}/${String(m[2]).padStart(2, "0")}/${m[1]}`;

  const digits = s.replace(/[^0-9]/g, "");
  if (digits.length === 8) return `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4, 8)}`;

  const parsed = new Date(s);
  return !isNaN(parsed.getTime()) ? Utilities.formatDate(parsed, timeZone, "dd/MM/yyyy") : digits;
}

function verifyStudentEmisAndDob(ss, inputEmis, inputDob, inputStd) {
  const fail = { ok: false, verified: true, matched: false, message: "EMIS/DOB not matching. Try again or Contact Teacher!" };
  const tz = ss.getSpreadsheetTimeZone() || "Asia/Kolkata";
  const cleanEmis = String(inputEmis || "").replace(/[^0-9]/g, "").trim();
  const cleanDob = normalizeDobForMatch(inputDob, tz);
  const cleanStd = String(inputStd || "").trim().toUpperCase();
  const emisSh = ss.getSheetByName(TAB_EMIS);
  if (!cleanEmis || !cleanDob || !emisSh) return fail;

  const range = emisSh.getDataRange();
  const rows = range.getValues();
  const disp = range.getDisplayValues();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i], d = disp[i] || r;
    const rowEmis = String(d[1] || r[1] || "").replace(/[^0-9]/g, "").trim();
    if (rowEmis !== cleanEmis) continue;

    const dob1 = normalizeDobForMatch(r[4], tz);
    const dob2 = normalizeDobForMatch(d[4], tz);
    if ((dob1 && dob1 === cleanDob) || (dob2 && dob2 === cleanDob)) {
      const rowStd = String(d[3] || r[3] || "").trim().toUpperCase();
      if (cleanStd && cleanStd !== "M" && rowStd) {
        const dRow = rowStd.replace(/[^0-9]/g, "");
        const dIn = cleanStd.replace(/[^0-9]/g, "");
        if (rowStd !== cleanStd && (!dRow || dRow !== dIn)) return fail;
      }
      return {
        ok: true, verified: true, matched: true,
        emis: rowEmis, name: String(d[2] || r[2] || "").trim(),
        std: rowStd, dob: dob1 || dob2
      };
    }
  }
  return fail;
}

function formatShortDateCell(val, fallback) {
  if (val instanceof Date && !isNaN(val.getTime())) return getTodayDDMMMYY(val);
  const s = String(val || "").trim();
  if (/^\d{2}[A-Za-z]{3}\d{2}$/.test(s)) return normalizeMonthCase(s);
  if (s) {
    const dt = new Date(s);
    if (!isNaN(dt.getTime())) return getTodayDDMMMYY(dt);
    return normalizeMonthCase(s.slice(0, 9));
  }
  return fallback ? normalizeMonthCase(fallback) : getTodayDDMMMYY();
}

function formatShortTimeCell(val) {
  if (val instanceof Date && !isNaN(val.getTime())) return getNowTimeHHMMSS(val);
  const s = String(val || "").trim();
  const m = s.match(/(\d{1,2}):(\d{2}):(\d{2})/);
  return m ? `${String(m[1]).padStart(2, "0")}:${m[2]}:${m[3]}` : s.slice(0, 8);
}

function formatShortUsedTimeCell(val, elapsedSec) {
  if (val instanceof Date && !isNaN(val.getTime())) return getNowTimeHHMMSS(val);
  const s = String(val || "").trim();
  const m = s.match(/(\d{1,2}):(\d{2}):(\d{2})/);
  if (m) return `${String(m[1]).padStart(2, "0")}:${m[2]}:${m[3]}`;
  const sec = Number(elapsedSec);
  if (!isNaN(sec) && sec >= 0) {
    const w = Math.floor(sec);
    return [Math.floor(w / 3600), Math.floor((w % 3600) / 60), w % 60].map(n => String(n).padStart(2, "0")).join(":");
  }
  return s.slice(0, 8);
}

function formatCompactHHMMSS(timeStr, d) {
  const digits = String(timeStr || "").replace(/[^0-9]/g, "");
  return digits.length >= 6 ? digits.slice(0, 6) : getNowTimeHHMMSS(d || new Date()).replace(/:/g, "");
}

function sanitizeToken(raw, fallback) {
  return String(raw || "").trim().toUpperCase().replace(/[^A-Z0-9]/g, "") || String(fallback || "ID").toUpperCase();
}

function normalizeStuId15(rawStuId, fallbackShortCode) {
  const cleaned = sanitizeToken(rawStuId, "");
  if (cleaned.length >= 15) return cleaned.slice(0, 15);
  if (cleaned.length > 0) return cleaned.padEnd(15, "0");
  return sanitizeToken(fallbackShortCode, ADMIN_SHORT_CODE).slice(0, 4).padEnd(4, "0").padEnd(15, "0");
}

function normalizeMediaTag(mediaType, ext) {
  const m = String(mediaType || "").trim().toUpperCase();
  if (m === "ST" || m === "STT") return "ST";
  if (m === "AU" || m === "AUDIO" || m === "SCR" || m === "SCREENSHOT") return "AU";
  const cleanExt = String(ext || "").trim().toLowerCase().replace(/^\./, "");
  return (cleanExt === "txt" || cleanExt === "stt") ? "ST" : "AU";
}

function parseLevelNumber(rawLvl, rawTag) {
  const n = Number(rawLvl);
  if (!isNaN(n) && n >= 1) return Math.floor(n);
  const m = String(rawTag || rawLvl || "").match(/L(?:evel)?\s*(\d+)/i);
  return m ? parseInt(m[1], 10) : 1;
}

function parseDayNumber(rawDayVal, rawLabel) {
  const n = Number(rawDayVal);
  if (!isNaN(n) && n >= 1 && n <= 3) return Math.floor(n);
  const m = String(rawLabel || rawDayVal || "").match(/(?:Day|D|T)\s*(\d+)/i);
  const d = m ? parseInt(m[1], 10) : 1;
  return (d >= 1 && d <= 3) ? d : 1;
}

function normalizeGameKey(raw) {
  const up = String(raw || "").trim().toUpperCase();
  return (up.indexOf("M514") === 0 || up === "M05") ? "M514" : up;
}

function buildMediaDriveFilename(gameCode, shortCode, levelId, questionId, ddmmmyy, hhmmss, ext, mediaType) {
  const gCode = sanitizeToken(gameCode, "M514").slice(0, 6);
  const sCode = sanitizeToken(shortCode, "0000").slice(0, 4);
  const lToken = "L" + String(parseLevelNumber(levelId, levelId));
  const qRaw = String(questionId || "Q1").trim().toUpperCase().replace(/[^A-Z0-9_-]/g, "");
  const qToken = qRaw ? (qRaw.charAt(0) === "Q" ? qRaw : "Q" + qRaw) : "Q1";
  const cleanExt = String(ext || "png").trim().toLowerCase().replace(/^\./, "");
  const mToken = normalizeMediaTag(mediaType, cleanExt);
  const dStr = normalizeMonthCase(String(ddmmmyy || getTodayDDMMMYY()).trim());
  const tStr = formatCompactHHMMSS(hhmmss);
  return `${gCode}_${sCode}_${lToken}_${qToken}_${mToken}_${dStr}-${tStr}.${cleanExt}`;
}

function normalizeImagePayload(dataUrl, imageBase64, imageMime) {
  const rawUrl = String(dataUrl || "").trim();
  if (rawUrl) {
    const match = rawUrl.match(/^data:([^;]+);base64,(.+)$/);
    if (match) return { mimeType: match[1], base64: match[2] };
  }
  const rawB64 = String(imageBase64 || "").trim();
  if (rawB64) {
    return {
      mimeType: String(imageMime || "image/png").trim() || "image/png",
      base64: rawB64.replace(/^data:[^;]+;base64,/, "")
    };
  }
  return null;
}

function createSharedDriveFile_(blob, folderId) {
  const folder = DriveApp.getFolderById(String(folderId || DRIVE_FOLDER_ID).trim() || DRIVE_FOLDER_ID);
  const file = folder.createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  const fileId = file.getId();
  return {
    fileId,
    fileName: file.getName(),
    viewUrl: file.getUrl(),
    previewUrl: `https://drive.google.com/uc?export=view&id=${fileId}`
  };
}

function saveDataUrlToDriveFolder(dataUrl, fileName, fallbackBase64, fallbackMime, folderId) {
  const payload = normalizeImagePayload(dataUrl, fallbackBase64, fallbackMime);
  if (!payload || !payload.base64) return null;
  return createSharedDriveFile_(Utilities.newBlob(Utilities.base64Decode(payload.base64), payload.mimeType, fileName), folderId);
}

function saveTextFileToDriveFolder(textContent, fileName, folderId) {
  return createSharedDriveFile_(Utilities.newBlob(String(textContent || ""), "text/plain;charset=utf-8", fileName), folderId);
}

function getOrCreateSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0 && headers && headers.length > 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sh;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function appendMediaLog_(mediaSh, row) {
  mediaSh.appendRow([
    normalizeMonthCase(row.date), row.time, row.shortCode, row.stuId15, row.studentName, row.gameCode,
    row.levelNum, row.dayNum, row.questionId, row.kind, row.mediaType, row.medium,
    row.chance, row.wordsText || "", row.rawText || "",
    row.file ? row.file.fileName : (row.fileName || ""),
    row.file ? row.file.fileId : "",
    row.file ? row.file.viewUrl : "",
    row.file ? row.file.previewUrl : ""
  ]);
}

function matchesFilter_(rCode, rStuId, rGame, rLvl, filterShortCode, filterStuId, filterGameCode, filterLevel) {
  if (filterShortCode && rCode !== filterShortCode) return false;
  if (filterStuId && rStuId !== filterStuId) return false;
  if (filterGameCode && normalizeGameKey(rGame) !== normalizeGameKey(filterGameCode) && rGame !== filterGameCode) return false;
  if (filterLevel > 0 && rLvl !== filterLevel) return false;
  return true;
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = String(p.action || "getDashboard").trim();

    if (action === "ping") {
      return jsonResponse({
        ok: true, status: "online", sheetId: SHEET_ID, driveFolderId: DRIVE_FOLDER_ID,
        adminShortCode: ADMIN_SHORT_CODE,
        minLevelsPerGame: MIN_LEVELS_PER_GAME, daysPerLevel: DAYS_PER_LEVEL
      });
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    if (action === "verifyEmisDob") {
      return jsonResponse(verifyStudentEmisAndDob(ss, p.emis || p.emisId, p.dob, p.std));
    }

    const filterShortCode = String(p.shortCode || p.code || "").trim().toUpperCase().slice(0, 4);
    const filterStuId = String(p.stuId || p.studentId || "").trim().toUpperCase().slice(0, 15);
    const filterGameCode = String(p.gameCode || p.game || "").trim().toUpperCase().slice(0, 6);
    const filterLevel = p.level ? parseLevelNumber(p.level, "") : 0;

    const mediaSh = getOrCreateSheet(ss, TAB_MEDIA_LOGS, MEDIA_HEADERS);
    const mediaRows = mediaSh.getDataRange().getValues();

    if (action === "getSTTLogs" || action === "getRecordings" || action === "getScreenshots") {
      const items = [];
      for (let i = 1; i < mediaRows.length; i++) {
        const r = mediaRows[i];
        const kind = String(r[9] || "").trim().toUpperCase();
        if (action === "getSTTLogs" && kind !== "STT") continue;
        if (action === "getRecordings" && kind !== "AUDIO") continue;
        if (action === "getScreenshots" && kind !== "SCREENSHOT") continue;

        const rCode = String(r[2] || "").trim().toUpperCase().slice(0, 4);
        const rStuId = String(r[3] || "").trim().toUpperCase();
        const rGame = String(r[5] || "").trim().toUpperCase().slice(0, 6);
        const rLvl = Number(r[6] || 1);
        if (!matchesFilter_(rCode, rStuId, rGame, rLvl, filterShortCode, filterStuId, filterGameCode, filterLevel)) continue;

        const base = {
          date: formatShortDateCell(r[0], ""),
          time: formatShortTimeCell(r[1]),
          shortCode: rCode,
          stuId: rStuId,
          studentName: String(r[4] || "").trim(),
          gameCode: rGame,
          level: rLvl,
          questionId: String(r[8] || "Q1").trim().toUpperCase(),
          mediaType: String(r[10] || "AU").trim(),
          fileName: String(r[15] || "").trim(),
          fileId: String(r[16] || "").trim(),
          viewUrl: String(r[17] || "").trim()
        };

        if (kind === "STT") {
          items.push(Object.assign(base, {
            medium: String(r[11] || "EN").trim().toUpperCase(),
            chance: Number(r[12] || 1),
            wordsText: String(r[13] || "").trim(),
            rawText: String(r[14] || "").trim()
          }));
        } else if (kind === "AUDIO") {
          items.push(Object.assign(base, {
            playUrl: base.fileId ? `https://drive.google.com/uc?export=download&id=${base.fileId}` : base.viewUrl,
            medium: String(r[11] || "EN").trim().toUpperCase(),
            chance: Number(r[12] || 1)
          }));
        } else {
          const dayVal = Number(r[7] || 1);
          items.push(Object.assign(base, {
            day: dayVal,
            trial: dayVal,
            previewUrl: String(r[18] || "").trim()
          }));
        }
      }

      items.reverse();
      const key = action === "getSTTLogs" ? "sttLogs" : (action === "getRecordings" ? "recordings" : "screenshots");
      return jsonResponse({ ok: true, shortCode: filterShortCode, stuId: filterStuId, gameCode: filterGameCode, [key]: items });
    }

    const screenshotsByStudent = {};
    for (let i = 1; i < mediaRows.length; i++) {
      const r = mediaRows[i];
      if (String(r[9] || "").trim().toUpperCase() !== "SCREENSHOT") continue;
      const rCode = String(r[2] || "").trim().toUpperCase().slice(0, 4);
      const rGameNorm = normalizeGameKey(r[5]);
      const rLvl = parseLevelNumber(r[6], "");
      const rDay = parseDayNumber(r[7], "");
      const viewUrl = String(r[17] || "").trim();
      const fileId = String(r[16] || "").trim();
      const link = viewUrl || (fileId ? `https://drive.google.com/file/d/${fileId}/view` : "");
      if (!rCode || !rGameNorm || !link) continue;

      const ldKey = `L${rLvl}-D${rDay}`;
      if (!screenshotsByStudent[rCode]) screenshotsByStudent[rCode] = {};
      if (!screenshotsByStudent[rCode][rGameNorm]) screenshotsByStudent[rCode][rGameNorm] = {};
      screenshotsByStudent[rCode][rGameNorm][ldKey] = {
        viewUrl: link,
        previewUrl: String(r[18] || "").trim() || (fileId ? `https://drive.google.com/uc?export=view&id=${fileId}` : link),
        fileName: String(r[15] || "").trim(),
        date: formatShortDateCell(r[0], ""),
        time: formatShortTimeCell(r[1])
      };
    }

    const gameSh = getOrCreateSheet(ss, TAB_GAME_DATA, GAME_HEADERS);
    const rows = gameSh.getDataRange().getValues();
    const records = [];
    const dayHistoryByStudent = {};

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const rCode = String(r[2] || "").trim().toUpperCase().slice(0, 4);
      const rGameRaw = String(r[4] || "").trim().toUpperCase();
      const rDbStuId = String(r[17] || "").trim().toUpperCase();
      if (!rCode || rCode.length < 4) continue;
      if (!matchesFilter_(rCode, rDbStuId, rGameRaw, 0, filterShortCode, filterStuId, filterGameCode, 0)) continue;

      const lvlNum = parseLevelNumber(r[7], r[8]);
      const dayNum = parseDayNumber(r[10], r[9]);
      const elapsedSec = Number(r[13] || 0);
      const dateStr = formatShortDateCell(r[0], "");
      const timeStr = formatShortTimeCell(r[1]);
      const usedTimeStr = formatShortUsedTimeCell(r[14], elapsedSec);
      const scoreVal = Number(r[11] || 0);
      const maxScoreVal = Number(r[12] || 0);
      const pct = maxScoreVal > 0 ? Math.round((scoreVal / maxScoreVal) * 100) : 0;
      const gNorm = normalizeGameKey(rGameRaw);
      const ldKey = `L${lvlNum}-D${dayNum}`;
      const shotObj = (screenshotsByStudent[rCode] && screenshotsByStudent[rCode][gNorm] && screenshotsByStudent[rCode][gNorm][ldKey]) || null;

      records.push({
        date: dateStr, time: timeStr, shortCode: rCode, studentName: String(r[3] || "").trim(),
        gameCode: rGameRaw, activityCode: String(r[5] || "").trim(), medium: String(r[6] || "EN").trim(),
        level: lvlNum, levelTag: String(r[8] || "").trim(), dayLabel: String(r[9] || `Day${dayNum}`).trim(),
        day: dayNum, trial: dayNum, score: `${scoreVal}/${maxScoreVal}-${pct}%`,
        rawScore: scoreVal, maxScore: maxScoreVal, elapsedSeconds: elapsedSec, usedTime: usedTimeStr,
        institution: String(r[15] || "").trim(), school: String(r[15] || "").trim(),
        whatsapp: String(r[16] || "").trim(), dbStuId: rDbStuId, stuId: rDbStuId,
        userType: String(r[18] || "Student").trim(), std: String(r[19] || "").trim(),
        place: String(r[20] || "").trim(), state: String(r[21] || "").trim(),
        country: String(r[22] || "").trim(), pinCode: String(r[23] || "").trim(),
        screenshotUrl: shotObj ? shotObj.viewUrl : ""
      });

      if (!dayHistoryByStudent[rCode]) dayHistoryByStudent[rCode] = {};
      if (!dayHistoryByStudent[rCode][gNorm]) dayHistoryByStudent[rCode][gNorm] = {};
      if (!dayHistoryByStudent[rCode][gNorm][ldKey]) dayHistoryByStudent[rCode][gNorm][ldKey] = [];
      if (dayHistoryByStudent[rCode][gNorm][ldKey].length < 3) {
        dayHistoryByStudent[rCode][gNorm][ldKey].push({
          subIndex: dayHistoryByStudent[rCode][gNorm][ldKey].length + 1,
          date: dateStr, time: timeStr, usedTime: usedTimeStr,
          screenshotUrl: shotObj ? shotObj.viewUrl : "",
          screenshotName: shotObj ? shotObj.fileName : ""
        });
      }
    }

    return jsonResponse({
      ok: true, adminShortCode: ADMIN_SHORT_CODE,
      minLevelsPerGame: MIN_LEVELS_PER_GAME, daysPerLevel: DAYS_PER_LEVEL,
      totalRecords: records.length, records,
      dayHistoryByStudent, trialHistoryByStudent: dayHistoryByStudent,
      screenshotsByStudent
    });
  } catch (err) {
    return jsonResponse({
      ok: false, error: err && err.message ? err.message : String(err),
      records: [], dayHistoryByStudent: {}, trialHistoryByStudent: {}, screenshotsByStudent: {}
    });
  }
}

function doPost(e) {
  try {
    let data = {};
    if (e && e.parameter && Object.keys(e.parameter).length > 0 && !(e.postData && e.postData.type === "application/json")) {
      data = Object.assign({}, e.parameter);
    }
    if (e && e.postData && e.postData.contents) {
      const raw = String(e.postData.contents).trim();
      if (raw.charAt(0) === "{") data = Object.assign(data, JSON.parse(raw));
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const userSh = getOrCreateSheet(ss, TAB_USER_DATA, USER_HEADERS);
    const gameSh = getOrCreateSheet(ss, TAB_GAME_DATA, GAME_HEADERS);
    const mediaSh = getOrCreateSheet(ss, TAB_MEDIA_LOGS, MEDIA_HEADERS);

    const now = new Date();
    const submittedDate = formatShortDateCell(data.submittedDate, getTodayDDMMMYY(now));
    const submittedTime = formatShortTimeCell(data.submittedTime) || getNowTimeHHMMSS(now);
    const shortCode = String(data.shortCode || data.code || ADMIN_SHORT_CODE).trim().toUpperCase().slice(0, 4);
    const isAdminCode = shortCode === ADMIN_SHORT_CODE;
    const stuId15 = normalizeStuId15(data.stuId || data.dbStuId || data.longStuId || data.studentId, shortCode);
    const userType = isAdminCode ? "Admin" : String(data.userType || "Student").trim();
    const stdVal = String(data.std || shortCode.charAt(0) || "5").trim().toUpperCase();
    const firstName = String(data.firstName || data.name || (isAdminCode ? "Admin" : "Student")).trim();
    const lastName = String(data.lastName || data.fatherName || "").trim();
    const studentName = String(data.studentName || `${firstName} ${lastName}`.trim() || (isAdminCode ? "Admin" : "Student")).trim();
    const institution = String(data.institution || data.school || "Panchayat Union Primary School, Anjalam Melur").trim();
    const gameCode = String(data.gameCode || "M514").trim().toUpperCase().slice(0, 6);
    const action = String(data.action || "").trim();

    if (action === "registerStudent") {
      if (!isAdminCode && userType === "Student") {
        const emisCheck = verifyStudentEmisAndDob(ss, data.emisId || data.emis, data.dob, stdVal);
        if (!emisCheck.matched) {
          return jsonResponse({ ok: false, verified: true, matched: false, message: "EMIS/DOB not matching. Try again or Contact Teacher!" });
        }
      }
      const rowValues = [
        submittedDate, submittedTime, shortCode, stuId15, userType, stdVal,
        String(data.gender || shortCode.charAt(1) || "B").trim().toUpperCase(),
        String(data.genderSerial || shortCode.slice(2, 4) || "15").trim(),
        firstName, lastName, studentName, String(data.dob || "").trim(),
        String(data.emisId || data.emis || "").trim(), String(data.cell || "").trim(),
        String(data.whatsapp || "").trim(), institution,
        String(data.place || "Anjalam Melur").trim(), String(data.state || "Tamil Nadu").trim(),
        String(data.country || "India").trim(), String(data.pinCode || data.pin || "630561").trim(), gameCode
      ];
      const uRows = userSh.getDataRange().getValues();
      let updatedRow = -1;
      for (let i = 1; i < uRows.length; i++) {
        const existingStuId = String(uRows[i][3] || "").trim().toUpperCase();
        const existingShort = String(uRows[i][2] || "").trim().toUpperCase();
        if ((stuId15 && existingStuId === stuId15) || (!existingStuId && existingShort === shortCode)) {
          updatedRow = i + 1;
          break;
        }
      }
      if (updatedRow > 0) userSh.getRange(updatedRow, 1, 1, rowValues.length).setValues([rowValues]);
      else userSh.appendRow(rowValues);
      return jsonResponse({ ok: true, action: "registerStudent", shortCode, stuId: stuId15, userType, gameCode, isAdmin: isAdminCode });
    }

    const levelNum = parseLevelNumber(data.level || data.levelNumber, data.levelTag);
    const questionId = String(data.questionId || data.itemContext || "Q1").trim().toUpperCase();
    const dayNum = parseDayNumber(data.day || data.trial || data.trialNumber, data.dayLabel || data.dayId);
    const mediumStr = String(data.medium || "EN").trim().toUpperCase();
    const chanceNum = Number(data.chance || 1);

    const baseMedia = {
      date: submittedDate, time: submittedTime, shortCode, stuId15, studentName,
      gameCode, levelNum, dayNum, questionId, medium: mediumStr, chance: chanceNum
    };

    if (action === "saveSTT") {
      const sttFileName = String(data.fileName || "").trim() ||
        buildMediaDriveFilename(gameCode, shortCode, levelNum, questionId, submittedDate, submittedTime, "txt", "ST");
      const wordsText = String(data.sttWords || "").trim();
      const rawText = String(data.sttRaw || wordsText).trim();
      const fileBody = [
        `Stu_ID: ${stuId15}`, `ShortCode: ${shortCode}`, `Name: ${studentName}`,
        `Game: ${gameCode}`, `Level: L${levelNum}`, `Day: D${dayNum}`, `Question: ${questionId}`,
        `Medium: ${mediumStr}`, `Chance: ${chanceNum}/3`, `Words: ${wordsText}`, `Raw: ${rawText}`,
        `SavedAt: ${submittedDate} ${submittedTime}`
      ].join("\n") + "\n";
      const savedStt = saveTextFileToDriveFolder(fileBody, sttFileName, data.folderId);
      appendMediaLog_(mediaSh, Object.assign(baseMedia, { kind: "STT", mediaType: "ST", wordsText, rawText, fileName: sttFileName, file: savedStt }));
      return jsonResponse({
        ok: true, action: "saveSTT", mediaType: "ST", stuId: stuId15,
        fileName: savedStt ? savedStt.fileName : sttFileName,
        fileId: savedStt ? savedStt.fileId : "",
        viewUrl: savedStt ? savedStt.viewUrl : ""
      });
    }

    const saveScreenshotToMedia = function (qKey) {
      const scrExt = String(data.screenshotExt || "png").trim().toLowerCase().replace(/^\./, "");
      const scrFileName = String(data.fileName || "").trim() ||
        buildMediaDriveFilename(gameCode, shortCode, levelNum, qKey, submittedDate, submittedTime, scrExt, "AU");
      const saved = saveDataUrlToDriveFolder(data.screenshotDataUrl, scrFileName, data.imageBase64, data.imageMime, data.folderId);
      if (saved) appendMediaLog_(mediaSh, Object.assign(baseMedia, { questionId: qKey, kind: "SCREENSHOT", mediaType: "AU", file: saved }));
      return saved;
    };

    const saveAudioToMedia = function (b64Raw, mimeRaw, qKey, customFileName, customTime) {
      const cleaned = String(b64Raw || "").replace(/^data:[^;]+;base64,/, "").replace(/\s+/g, "").trim();
      if (!cleaned) return null;
      const cleanMime = String(mimeRaw || "audio/webm").split(";")[0].trim() || "audio/webm";
      const ext = cleanMime.split("/")[1].replace("mpeg", "mp3").replace("x-wav", "wav");
      const recFileName = customFileName ||
        buildMediaDriveFilename(gameCode, shortCode, levelNum, qKey, submittedDate, customTime || submittedTime, ext, "AU");
      const saved = saveDataUrlToDriveFolder("data:" + cleanMime + ";base64," + cleaned, recFileName, null, null, data.folderId);
      if (saved) appendMediaLog_(mediaSh, Object.assign(baseMedia, { time: customTime || submittedTime, questionId: qKey, kind: "AUDIO", mediaType: "AU", file: saved }));
      return saved;
    };

    if (action === "saveScreenshot") {
      const savedScreenshot = saveScreenshotToMedia(questionId);
      return jsonResponse({ ok: Boolean(savedScreenshot), action: "saveScreenshot", mediaType: "AU", stuId: stuId15, screenshot: savedScreenshot });
    }

    if (action === "saveVoiceQA") {
      const savedVoice = saveAudioToMedia(data.audioBase64, data.audioMime, questionId, String(data.fileName || "").trim(), submittedTime);
      return jsonResponse({ ok: Boolean(savedVoice), action: "saveVoiceQA", mediaType: "AU", stuId: stuId15, recording: savedVoice });
    }

    const activityCode = String(data.activityCode || data.levelCode || `${levelNum}.1`).trim();
    const levelTag = String(data.levelTag || `Level${levelNum}-${gameCode}-${activityCode}`).trim();
    const dayLabel = String(data.dayLabel || data.dayId || `Day${dayNum}`).trim();
    const score = Number(data.score || 0);
    const maxScore = Number(data.maxScore || 0);
    const elapsedSeconds = Number(data.elapsedSeconds || data.durationSec || 0);
    const usedTime = formatShortUsedTimeCell(data.usedTime, elapsedSeconds);

    let isDuplicateToday = false;
    if (!isAdminCode) {
      const gRows = gameSh.getDataRange().getValues();
      for (let i = 1; i < gRows.length; i++) {
        const r = gRows[i];
        const rowStuId = String(r[17] || "").trim().toUpperCase();
        const rowShort = String(r[2] || "").trim().toUpperCase();
        const sameUser = rowStuId ? rowStuId === stuId15 : rowShort === shortCode;
        if (
          sameUser &&
          normalizeGameKey(r[4]) === normalizeGameKey(gameCode) &&
          parseLevelNumber(r[7], r[8]) === levelNum &&
          parseDayNumber(r[10], r[9]) === dayNum &&
          formatShortDateCell(r[0], "") === submittedDate
        ) {
          isDuplicateToday = true;
          break;
        }
      }
    }

    if (!isDuplicateToday) {
      gameSh.appendRow([
        submittedDate, submittedTime, shortCode, studentName, gameCode, activityCode,
        String(data.medium || "EN").trim(), levelNum, levelTag, dayLabel, dayNum,
        score, maxScore, elapsedSeconds, usedTime, institution,
        String(data.whatsapp || "").trim(), stuId15, userType, stdVal,
        String(data.place || "Anjalam Melur").trim(), String(data.state || "Tamil Nadu").trim(),
        String(data.country || "India").trim(), String(data.pinCode || data.pin || "630561").trim()
      ]);
    }

    let savedScreenshot = null;
    if (data.screenshotDataUrl || data.imageBase64) savedScreenshot = saveScreenshotToMedia(questionId);

    const savedRecordings = [];
    if (data.recordings && typeof data.recordings === "object") {
      Object.keys(data.recordings).forEach(function (k, idx) {
        const val = String(data.recordings[k] || "").trim();
        if (!val) return;
        const mMatch = val.match(/^data:([^;]+);base64,(.+)$/i);
        if (!mMatch) return;
        const offsetTime = String(Number(formatCompactHHMMSS(submittedTime, now)) + idx).padStart(6, "0");
        const rec = saveAudioToMedia(mMatch[2], mMatch[1], String(k || "Q1").toUpperCase(), "", offsetTime);
        if (rec) savedRecordings.push(rec);
      });
    }
    if (data.audioBase64) {
      const rec = saveAudioToMedia(data.audioBase64, data.audioMime, questionId, String(data.fileName || "").trim(), submittedTime);
      if (rec) savedRecordings.push(rec);
    }

    return jsonResponse({
      ok: true, duplicateToday: isDuplicateToday, isAdmin: isAdminCode, stuId: stuId15,
      screenshot: savedScreenshot, recordingsCount: savedRecordings.length,
      message: isDuplicateToday
        ? `L${levelNum}-D${dayNum} (${dayLabel}) for ${gameCode} already logged today; screenshot recorded.`
        : `Saved ${gameCode} L${levelNum}-D${dayNum} (${score}/${maxScore}) for ${stuId15}.`
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}
