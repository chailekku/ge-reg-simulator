/**
 * GE KKU Reg Simulator — Apps Script backend
 *
 * Handles two things behind one Web App:
 *   1) action = "evaluation" (default, backward compatible with the existing
 *      evaluation form — the frontend does not send `action` for it)
 *   2) action = "recommend"  — AI course recommendation powered by
 *      KKU IntelSphere (https://gen.ai.kku.ac.th/docs/api)
 *
 * ── Setup (do this once, in this Apps Script project) ──────────────────────
 * Project Settings → Script Properties, add:
 *   INTELSPHERE_API_KEY   = <your KKU IntelSphere API key>
 *   INTELSPHERE_MODEL_NAME = gpt-5   (optional, defaults to "gpt-5";
 *                                     must match a `name` returned by
 *                                     GET /chat/models-list)
 *
 * Then run `syncCourseMetaFromGenEdu` once (and periodically, e.g. via a
 * time-driven trigger) to build the course_meta cache described below.
 * ─────────────────────────────────────────────────────────────────────────
 */

var SHEET_ID = '1sQY1bK8kxDfoTtQyZXTOQXZt8oQdRHPcnOYKWdtkLdA';
var REG_SHEET_NAME = 'reg';
var EVAL_SHEET_NAME = 'evalution';
var COURSE_META_SHEET_NAME = 'course_meta';
var AI_LOG_SHEET_NAME = 'ai_recommend_logs';

var INTELSPHERE_BASE_URL = 'https://gen.ai.kku.ac.th/api/v1';
var DEFAULT_MODEL_NAME = 'gpt-5';
var MAX_CANDIDATE_SECTIONS = 70; // caps prompt size / token usage per request
var MAX_RECOMMENDATIONS = 8;

// ─────────────────────────────────────────────────────────────────────────
// Entry points
// ─────────────────────────────────────────────────────────────────────────

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var action = data.action || 'evaluation';
    var result;

    if (action === 'evaluation') {
      result = handleEvaluation(data);
    } else if (action === 'recommend') {
      result = handleRecommend(data);
    } else {
      result = { result: 'error', error: 'Unknown action: ' + action };
    }

    return jsonResponse(result);
  } catch (error) {
    return jsonResponse({ result: 'error', error: error.toString() });
  }
}

// รองรับ Preflight Request (CORS) สำหรับ fetch API
function doOptions(e) {
  return ContentService.createTextOutput('')
                       .setHeaders({
                         'Access-Control-Allow-Origin': '*',
                         'Access-Control-Allow-Methods': 'POST, GET, OPTIONS',
                         'Access-Control-Allow-Headers': 'Content-Type'
                       });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
                       .setMimeType(ContentService.MimeType.JSON)
                       .setHeaders({
                         'Access-Control-Allow-Origin': '*',
                         'Access-Control-Allow-Methods': 'POST, GET, OPTIONS',
                         'Access-Control-Allow-Headers': 'Content-Type'
                       });
}

// ─────────────────────────────────────────────────────────────────────────
// Evaluation (unchanged behaviour, extracted from the original doPost)
// ─────────────────────────────────────────────────────────────────────────

function handleEvaluation(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(EVAL_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(EVAL_SHEET_NAME);
    sheet.appendRow([
      'Timestamp',
      'Status',
      'Faculty',
      'Usability',
      'Data Accuracy',
      'Utility',
      'Suggestion'
    ]);
  }

  sheet.appendRow([
    new Date(),
    data.status,
    data.faculty,
    parseInt(data.usability, 10),
    parseInt(data.accuracy, 10),
    parseInt(data.utility, 10),
    data.suggestion || ''
  ]);

  return { result: 'success' };
}

// ─────────────────────────────────────────────────────────────────────────
// AI course recommendation (action = "recommend")
// ─────────────────────────────────────────────────────────────────────────

function handleRecommend(data) {
  var apiKey = PropertiesService.getScriptProperties().getProperty('INTELSPHERE_API_KEY');
  if (!apiKey) {
    return { result: 'error', error: 'ยังไม่ได้ตั้งค่า INTELSPHERE_API_KEY ใน Script Properties ของ Apps Script' };
  }

  var yearSemester = String(data.yearSemester || '').trim();
  if (!yearSemester) {
    return { result: 'error', error: 'กรุณาระบุปีการศึกษา/ภาคเรียนที่ต้องการค้นหา' };
  }

  // 1) Ground the request in the *actual* registration data for the chosen
  //    semester — this is enforced server-side, not left to the model.
  var candidates = buildCandidateSections(data, yearSemester);
  if (candidates.length === 0) {
    return {
      result: 'success',
      summary: 'ไม่พบรายวิชาที่เปิดสอนตรงตามเงื่อนไขที่เลือกในภาคการศึกษา ' + yearSemester,
      recommendations: []
    };
  }

  if (candidates.length > MAX_CANDIDATE_SECTIONS) {
    candidates = prioritizeCandidates(candidates, data).slice(0, MAX_CANDIDATE_SECTIONS);
  }

  // 2) Enrich each candidate with skills / description scraped from
  //    genedu.kku.ac.th ahead of time (see syncCourseMetaFromGenEdu below).
  enrichWithCourseMeta(candidates);

  // 3) Ask IntelSphere to pick from *only* this candidate list.
  var modelName = PropertiesService.getScriptProperties().getProperty('INTELSPHERE_MODEL_NAME') || DEFAULT_MODEL_NAME;
  var modelId = resolveModelId(modelName, apiKey);
  var prompt = buildRecommendPrompt(candidates, data, yearSemester);
  var aiResponse = callIntelSphereChat(modelId, prompt.system, prompt.user, apiKey);
  var parsed = parseAIRecommendation(aiResponse.content);

  // 4) Never trust the model's output blindly — drop anything that isn't an
  //    exact match against a real, currently-offered section.
  var validated = validateRecommendations(parsed.recommendations, candidates).slice(0, MAX_RECOMMENDATIONS);

  logAIRecommendation(data, yearSemester, candidates.length, validated.length, aiResponse.usage);

  return {
    result: 'success',
    summary: parsed.summary || '',
    recommendations: validated
  };
}

function buildCandidateSections(data, yearSemester) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(REG_SHEET_NAME);
  if (!sheet) return [];

  var values = sheet.getDataRange().getValues();
  var headers = values[0];
  var idx = {};
  headers.forEach(function (h, i) { idx[h] = i; });

  var desiredDays = data.desiredDays || [];
  var campus = data.campus || 'All';
  var programSystem = data.programSystem || 'All';
  var timeStart = data.timeStart || '';
  var timeEnd = data.timeEnd || '';
  var filterStartVal = timeStart ? parseTimeToHour(timeStart) : -1;
  var filterEndVal = timeEnd ? parseTimeToHour(timeEnd) : 25;

  var result = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var courseIdName = row[idx['Course_ID_Name']];
    if (!courseIdName) continue;

    var rowYearSemester = String(row[idx['Year_Semester']] || '').trim();
    if (rowYearSemester !== yearSemester) continue; // must match the chosen semester exactly

    var day = String(row[idx['Day']] || '').trim();
    if (desiredDays.length > 0 && desiredDays.indexOf(day) === -1) continue;

    var timeStr = String(row[idx['Time']] || '').trim();
    var t = parseTimeRange(timeStr);
    if (filterStartVal !== -1 && t.start < filterStartVal) continue;
    if (filterEndVal !== 25 && t.end > filterEndVal) continue;

    var rowCampus = row[idx['Campus']] || 'ไม่ระบุ';
    if (campus !== 'All' && rowCampus !== campus) continue;

    var rowProgram = row[idx['Program_System']] || 'ไม่ระบุ';
    if (programSystem !== 'All' && rowProgram !== programSystem) continue;

    result.push({
      courseIdName: courseIdName,
      courseID: row[idx['Course_ID']],
      sectionNo: String(row[idx['Section']]),
      day: day,
      time: timeStr,
      instructor: row[idx['Instructor']],
      credits: String(row[idx['Credit']] || '0').split('(')[0].trim(),
      campus: rowCampus,
      programSystem: rowProgram,
      core: row[idx['Core']] || 'ไม่ระบุ',
      room: row[idx['Room']] || '-',
      seatTotal: parseInt(row[idx['Seat_Total']], 10) || 0,
      seatReg: parseInt(row[idx['Seat_Registration']], 10) || 0,
      yearSemester: rowYearSemester
    });
  }
  return result;
}

function prioritizeCandidates(candidates, data) {
  var desiredCores = data.desiredCores || [];
  return candidates.slice().sort(function (a, b) {
    var scoreA = desiredCores.indexOf(a.core) !== -1 ? 1 : 0;
    var scoreB = desiredCores.indexOf(b.core) !== -1 ? 1 : 0;
    return scoreB - scoreA;
  });
}

function enrichWithCourseMeta(candidates) {
  var meta = loadCourseMetaMap();
  candidates.forEach(function (c) {
    var m = meta[c.courseID] || meta[c.courseIdName];
    if (m) {
      c.skills = m.skills;
      c.description = m.description;
    }
  });
}

function loadCourseMetaMap() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(COURSE_META_SHEET_NAME);
  var map = {};
  if (!sheet) return map;

  var values = sheet.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var code = row[0];
    if (!code) continue;
    map[code] = {
      core: row[1] || '',
      skills: row[2] ? String(row[2]).split('|').map(function (s) { return s.trim(); }).filter(Boolean) : [],
      description: row[3] || ''
    };
  }
  return map;
}

function resolveModelId(modelName, apiKey) {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'intelsphere_model_id_' + modelName;
  var cached = cache.get(cacheKey);
  if (cached) return Number(cached);

  var resp = UrlFetchApp.fetch(INTELSPHERE_BASE_URL + '/chat/models-list', {
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + apiKey },
    muteHttpExceptions: true
  });

  if (resp.getResponseCode() !== 200) {
    throw new Error('ไม่สามารถดึงรายชื่อโมเดลจาก IntelSphere ได้: ' + resp.getContentText());
  }

  var list = JSON.parse(resp.getContentText());
  var models = list.data || list; // defensive: handle either {data:[...]} or a bare array
  var found = null;
  for (var i = 0; i < models.length; i++) {
    var name = String(models[i].name || models[i].id || '').toLowerCase();
    if (name.indexOf(modelName.toLowerCase()) !== -1) {
      found = models[i];
      break;
    }
  }
  if (!found) {
    throw new Error('ไม่พบโมเดลชื่อ "' + modelName + '" ในรายการโมเดลที่ใช้งานได้ของ IntelSphere');
  }

  cache.put(cacheKey, String(found.id), 6 * 60 * 60); // CacheService max TTL = 6 ชั่วโมง
  return found.id;
}

function buildRecommendPrompt(candidates, data, yearSemester) {
  var system = [
    'คุณคือผู้ช่วยแนะนำรายวิชาศึกษาทั่วไป (GE) ของมหาวิทยาลัยขอนแก่น',
    'กติกาสำคัญที่ต้องทำตามอย่างเคร่งครัด:',
    '1) แนะนำได้เฉพาะรายวิชา/กลุ่มเรียนที่อยู่ใน "รายการวิชาที่เปิดสอน" ที่ให้มาเท่านั้น ห้ามสร้างหรือสมมติวิชา รหัสวิชา กลุ่มเรียน วัน หรือเวลาขึ้นมาเอง',
    '2) รายวิชาทั้งหมดที่ให้มาเปิดสอนในภาคการศึกษา ' + yearSemester + ' อยู่แล้ว ห้ามแนะนำวิชานอกภาคการศึกษานี้',
    '3) ต้องระบุ courseIdName และ sectionNo ให้ตรงกับที่ให้มาทุกตัวอักษร',
    '4) ตอบกลับเป็น JSON เท่านั้น ห้ามมีข้อความอื่นนอกเหนือจาก JSON ตามโครงสร้างนี้:',
    '   {"summary": string, "recommendations": [{"courseIdName": string, "sectionNo": string, "reason": string}]}',
    '5) แนะนำไม่เกิน ' + MAX_RECOMMENDATIONS + ' รายการ เรียงจากตรงความต้องการของนักศึกษามากไปน้อย',
    '6) เขียน reason และ summary เป็นภาษาไทย กระชับ เข้าใจง่าย อธิบายว่าทำไมวิชานี้ตรงกับแก่น/เวลา/ทักษะที่นักศึกษาต้องการ'
  ].join('\n');

  var userPayload = {
    ความต้องการของนักศึกษา: {
      ปีการศึกษา_ภาคเรียน: yearSemester,
      แก่นการเรียนรู้ที่สนใจ: data.desiredCores || [],
      วันที่สะดวก: data.desiredDays && data.desiredDays.length ? data.desiredDays : 'ไม่ระบุ',
      ช่วงเวลาที่สะดวก: (data.timeStart || 'ไม่ระบุ') + ' - ' + (data.timeEnd || 'ไม่ระบุ'),
      ทักษะที่ต้องการพัฒนา: data.skillsGoal || 'ไม่ระบุ'
    },
    รายการวิชาที่เปิดสอน: candidates.map(function (c) {
      return {
        courseIdName: c.courseIdName,
        sectionNo: c.sectionNo,
        core: c.core,
        day: c.day,
        time: c.time,
        credits: c.credits,
        campus: c.campus,
        skills: c.skills || [],
        description: c.description || ''
      };
    })
  };

  return { system: system, user: JSON.stringify(userPayload) };
}

function callIntelSphereChat(modelId, systemPrompt, userPrompt, apiKey) {
  var payload = {
    model: modelId,
    messages: [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userPrompt }
    ],
    temperature: 0.3,
    max_tokens: 1500
  };

  var resp = UrlFetchApp.fetch(INTELSPHERE_BASE_URL + '/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'Authorization': 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  var body = resp.getContentText();

  if (code !== 200) {
    var errMsg = body;
    try {
      var errJson = JSON.parse(body);
      errMsg = errJson.error || errJson.message || body;
    } catch (e) { /* keep raw body */ }
    throw new Error('IntelSphere API error (' + code + '): ' + errMsg);
  }

  var json = JSON.parse(body);
  var content = (json.choices && json.choices[0] && json.choices[0].message) ? json.choices[0].message.content : '';
  return { content: content, usage: json.usage || null };
}

function parseAIRecommendation(content) {
  if (!content) return { summary: '', recommendations: [] };

  var jsonStr = content.trim();
  var firstBrace = jsonStr.indexOf('{');
  var lastBrace = jsonStr.lastIndexOf('}');
  if (firstBrace !== -1 && lastBrace !== -1) {
    jsonStr = jsonStr.slice(firstBrace, lastBrace + 1);
  }

  try {
    var parsed = JSON.parse(jsonStr);
    return {
      summary: parsed.summary || '',
      recommendations: Array.isArray(parsed.recommendations) ? parsed.recommendations : []
    };
  } catch (e) {
    // โมเดลไม่ได้ตอบเป็น JSON ที่ถูกต้อง — ส่งข้อความดิบกลับเป็น summary แทน ไม่มี recommendations
    return { summary: content.slice(0, 500), recommendations: [] };
  }
}

// ป้องกันไม่ให้ AI "มั่ว" วิชา/กลุ่มเรียนที่ไม่มีอยู่จริง — เก็บเฉพาะรายการที่ตรงกับ
// candidate ที่ระบบกรองมาแล้วเท่านั้น ทุกรายการที่ AI ตอบมาแต่จับคู่ไม่ได้จะถูกตัดทิ้งเงียบๆ
function validateRecommendations(aiRecs, candidates) {
  var byKey = {};
  candidates.forEach(function (c) {
    byKey[c.courseIdName + '__' + c.sectionNo] = c;
  });

  var seen = {};
  var result = [];
  (aiRecs || []).forEach(function (rec) {
    var key = rec.courseIdName + '__' + String(rec.sectionNo);
    var match = byKey[key];
    if (match && !seen[key]) {
      seen[key] = true;
      result.push({
        courseIdName: match.courseIdName,
        sectionNo: match.sectionNo,
        day: match.day,
        time: match.time,
        instructor: match.instructor,
        credits: match.credits,
        campus: match.campus,
        programSystem: match.programSystem,
        core: match.core,
        room: match.room,
        seatTotal: match.seatTotal,
        seatReg: match.seatReg,
        skills: match.skills || [],
        reason: rec.reason || ''
      });
    }
  });
  return result;
}

function logAIRecommendation(data, yearSemester, candidateCount, recommendedCount, usage) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(AI_LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(AI_LOG_SHEET_NAME);
      sheet.appendRow(['Timestamp', 'YearSemester', 'DesiredCores', 'DesiredDays', 'SkillsGoal', 'CandidateCount', 'RecommendedCount', 'PromptTokens', 'CompletionTokens', 'TotalTokens']);
    }
    sheet.appendRow([
      new Date(),
      yearSemester,
      (data.desiredCores || []).join(', '),
      (data.desiredDays || []).join(', '),
      data.skillsGoal || '',
      candidateCount,
      recommendedCount,
      usage ? usage.prompt_tokens : '',
      usage ? usage.completion_tokens : '',
      usage ? usage.total_tokens : ''
    ]);
  } catch (e) {
    // การ log ล้มเหลวต้องไม่กระทบผลลัพธ์หลักที่ส่งกลับให้ผู้ใช้
  }
}

function parseTimeRange(tStr) {
  if (!tStr) return { start: 0, end: 0 };
  if (tStr.indexOf('-') === -1) {
    var val = parseTimeToHour(tStr);
    return { start: val, end: val };
  }
  var parts = tStr.split('-');
  return { start: parseTimeToHour(parts[0]), end: parseTimeToHour(parts[1]) };
}

function parseTimeToHour(t) {
  var hm = String(t).trim().split(':');
  var h = parseInt(hm[0], 10) || 0;
  var m = parseInt(hm[1], 10) || 0;
  return h + (m / 60);
}

// ─────────────────────────────────────────────────────────────────────────
// course_meta cache — crawls genedu.kku.ac.th course detail pages so the
// recommendation prompt can be grounded with real skills/description data
// without scraping live inside a user-facing request.
//
// Run manually from the Apps Script editor (select `syncCourseMetaFromGenEdu`
// and click Run), or wire it to a time-driven trigger (Triggers → Add Trigger
// → syncCourseMetaFromGenEdu → Time-driven → e.g. daily).
//
// ⚠️ The HTML parsing below (parseCourseHtml) is based on inspecting a sample
// course page (Tutor LMS on WordPress). Page markup can change — before
// running the full sync, call `debugPreviewCourseMeta('GE341511')` (or any
// real course code) from the Apps Script editor and check the Execution log
// to confirm `core`/`skills`/`description` are extracted correctly; tweak the
// regexes in parseCourseHtml if the site markup differs.
// ─────────────────────────────────────────────────────────────────────────

function syncCourseMetaFromGenEdu() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var regSheet = ss.getSheetByName(REG_SHEET_NAME);
  if (!regSheet) throw new Error('ไม่พบชีต "' + REG_SHEET_NAME + '"');

  var regValues = regSheet.getDataRange().getValues();
  var regHeaders = regValues[0];
  var courseIdCol = regHeaders.indexOf('Course_ID');
  if (courseIdCol === -1) throw new Error('ไม่พบคอลัมน์ Course_ID ในชีต ' + REG_SHEET_NAME);

  var courseCodes = {};
  for (var r = 1; r < regValues.length; r++) {
    var code = regValues[r][courseIdCol];
    if (code) courseCodes[code] = true;
  }

  var metaSheet = ss.getSheetByName(COURSE_META_SHEET_NAME);
  if (!metaSheet) {
    metaSheet = ss.insertSheet(COURSE_META_SHEET_NAME);
    metaSheet.appendRow(['Course_ID', 'Core_Category_Text', 'Skills', 'Description', 'LastUpdated', 'Status']);
  }

  var existing = metaSheet.getDataRange().getValues();
  var rowIndexByCode = {};
  for (var i = 1; i < existing.length; i++) {
    rowIndexByCode[existing[i][0]] = i + 1; // 1-based sheet row
  }

  var codes = Object.keys(courseCodes);
  codes.forEach(function (code) {
    try {
      var parsed = fetchAndParseCourse(code);
      upsertCourseMetaRow(metaSheet, rowIndexByCode, code, parsed.core, parsed.skills, parsed.description, parsed.status);
    } catch (err) {
      upsertCourseMetaRow(metaSheet, rowIndexByCode, code, '', [], '', 'error: ' + err);
    }
  });
}

function fetchAndParseCourse(courseCode) {
  var slug = courseCode.toLowerCase().replace(/^([a-z]{2})(\d{3})(\d{3})$/, '$1-$2-$3');
  var url = 'https://genedu.kku.ac.th/courses/' + slug + '/';
  var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

  if (resp.getResponseCode() !== 200) {
    return { core: '', skills: [], description: '', status: 'not_found (' + resp.getResponseCode() + ')' };
  }

  var html = resp.getContentText();
  var parsed = parseCourseHtml(html);
  parsed.status = 'ok';
  return parsed;
}

function parseCourseHtml(html) {
  var core = '';
  var coreMatch = html.match(/แก่นที่[^<\n]{0,80}/);
  if (coreMatch) core = coreMatch[0].trim();

  var skills = [];
  // Tutor LMS skill/category tags typically render as links containing
  // "tutor-course-filter-category" — collect their link text.
  var skillRegex = /tutor-course-filter-category=\d+[^>]*>([^<]+)</g;
  var m;
  while ((m = skillRegex.exec(html)) !== null) {
    var skill = m[1].replace(/&amp;/g, '&').trim();
    if (skill && skills.indexOf(skill) === -1) skills.push(skill);
  }

  var description = '';
  var descMatch = html.match(/<div[^>]*course-details[^>]*>([\s\S]{0,1500}?)<\/div>/i);
  if (descMatch) {
    description = descMatch[1].replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 500);
  }

  return { core: core, skills: skills, description: description };
}

function upsertCourseMetaRow(sheet, rowIndexByCode, code, core, skills, description, status) {
  var rowData = [code, core, skills.join('|'), description, new Date(), status];
  var existingRow = rowIndexByCode[code];
  if (existingRow) {
    sheet.getRange(existingRow, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
    rowIndexByCode[code] = sheet.getLastRow();
  }
}

// ─────────────────────────────────────────────────────────────────────────
// Debug helpers — run these from the Apps Script editor (Run ▶) and check
// View → Logs / Execution log.
// ─────────────────────────────────────────────────────────────────────────

function debugPreviewCourseMeta(courseCode) {
  var parsed = fetchAndParseCourse(courseCode);
  Logger.log(JSON.stringify(parsed, null, 2));
  return parsed;
}

function debugListModels() {
  var apiKey = PropertiesService.getScriptProperties().getProperty('INTELSPHERE_API_KEY');
  var resp = UrlFetchApp.fetch(INTELSPHERE_BASE_URL + '/chat/models-list', {
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + apiKey },
    muteHttpExceptions: true
  });
  Logger.log(resp.getResponseCode() + ' ' + resp.getContentText());
}
