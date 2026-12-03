const SHEET_NAMES = {
  QUESTIONS: "Questions",
  STUDENTS: "Students",
  ASSIGNMENTS: "Assignments",
  RESULTS: "Results",
  EVENTS: "Schedule_Events"
};

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  }
  return sheet;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function safeJsonParse(str, fallback) {
  if (!str) return fallback;
  try {
    return JSON.parse(String(str));
  } catch (e) {
    return fallback;
  }
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : "getQuestions";

  // 1. Fetch Students
  if (action === "getStudents") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.STUDENTS, ["Student ID", "Name", "DOB", "Email", "Created At"]);
    const rows = sheet.getDataRange().getValues();
    const students = [];
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i][1]) continue;
      students.push({
        id: String(rows[i][0] || "").trim(),
        name: String(rows[i][1] || "").trim(),
        dob: formatDateISO(rows[i][2]),
        email: String(rows[i][3] || "").trim()
      });
    }
    return jsonResponse(students);
  }

  // 2. Fetch Assignments
  if (action === "getAssignments") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.ASSIGNMENTS, [
      "Student ID", "Student Name", "Paper ID", "Paper Title", "Status",
      "Attempt Date", "Main Score", "Reattempt 1", "Reattempt 2", "Reattempt 3"
    ]);
    const rows = sheet.getDataRange().getValues();
    const assignments = [];
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i][0] && !rows[i][1]) continue;
      assignments.push({
        studentId: String(rows[i][0] || "").trim(),
        studentName: String(rows[i][1] || "").trim(),
        paperId: String(rows[i][2] || "").trim(),
        paperTitle: String(rows[i][3] || "").trim(),
        status: String(rows[i][4] || "NOT_ATTEMPTED").trim(),
        attemptDate: rows[i][5] ? String(rows[i][5]).trim() : "",
        score: rows[i][6] !== "" ? rows[i][6] : null,
        mainScore: rows[i][6] !== "" ? rows[i][6] : null,
        reattempt1Score: rows[i][7] !== "" ? rows[i][7] : null,
        reattempt2Score: rows[i][8] !== "" ? rows[i][8] : null,
        reattempt3Score: rows[i][9] !== "" ? rows[i][9] : null
      });
    }
    return jsonResponse(assignments);
  }

  // 3. Fetch Results (including per-question marked answers)
  if (action === "getResults") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.RESULTS, [
      "Timestamp", "Student ID", "Student Name", "Test ID", "Test Title",
      "Attempt Label", "Attempt Number", "Attempt Date", "Score", "Main Score",
      "Accuracy", "Details JSON", "Question Responses JSON"
    ]);
    const rows = sheet.getDataRange().getValues();
    const results = [];
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i][1] && !rows[i][2]) continue;
      const details = safeJsonParse(rows[i][11], {});
      const responsesPayload = safeJsonParse(rows[i][12], {});
      const userAnswers = responsesPayload.userAnswers || details.userAnswers || (typeof responsesPayload === "object" && !responsesPayload.userAnswers ? responsesPayload : {});
      const userStatus = responsesPayload.userStatus || details.userStatus || [];

      results.push({
        timestamp: rows[i][0] ? String(rows[i][0]) : "",
        studentId: String(rows[i][1] || "").trim(),
        studentName: String(rows[i][2] || "").trim(),
        testId: String(rows[i][3] || "").trim(),
        testTitle: String(rows[i][4] || "").trim(),
        attemptLabel: String(rows[i][5] || "Main-Test").trim(),
        attemptNumber: rows[i][6] || 1,
        attemptDate: rows[i][7] ? String(rows[i][7]).trim() : "",
        score: rows[i][8] !== "" ? rows[i][8] : null,
        mainScore: rows[i][9] !== "" ? rows[i][9] : null,
        accuracy: rows[i][10] !== "" ? rows[i][10] : "0.0",
        totalCorrect: details.totalCorrect !== undefined ? details.totalCorrect : null,
        totalIncorrect: details.totalIncorrect !== undefined ? details.totalIncorrect : null,
        totalSkipped: details.totalSkipped !== undefined ? details.totalSkipped : null,
        sections: details.sections || {},
        userAnswers: userAnswers,
        userStatus: userStatus
      });
    }
    return jsonResponse(results);
  }

  // 4. Fetch Scheduled Events & Reminders
  if (action === "getEvents") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.EVENTS, [
      "event_id", "created_by", "target_student_id", "title", "type",
      "due_date", "notify_email", "notes", "reminder_sent"
    ]);
    const rows = sheet.getDataRange().getValues();
    const events = [];
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i][0]) continue;
      events.push({
        eventId: String(rows[i][0]).trim(),
        createdBy: String(rows[i][1] || "ADMIN").trim(),
        targetStudentId: String(rows[i][2] || "ALL").trim(),
        title: String(rows[i][3] || "").trim(),
        type: String(rows[i][4] || "REMINDER").trim(),
        dueDate: String(rows[i][5] || "").trim(),
        notifyEmail: String(rows[i][6] || "").trim(),
        notes: String(rows[i][7] || "").trim(),
        reminderSent: String(rows[i][8] || "FALSE").toUpperCase() === "TRUE"
      });
    }
    return jsonResponse(events);
  }

  // 5. GitHub Actions CRON Endpoint: Check and Send Due Reminders
  if (action === "checkAndSendReminders") {
    return dispatchDueReminders(ss);
  }

  // 6. Default: Fetch Questions (with Group & Subject)
  const qSheet = getOrCreateSheet(ss, SHEET_NAMES.QUESTIONS, [
    "test_name", "q_id", "section", "type", "question_text",
    "option_a", "option_b", "option_c", "option_d", "correct_ans",
    "explanation", "positive_marks", "negative_marks", "duration_mins",
    "svg_code", "group", "subject"
  ]);
  const qRows = qSheet.getDataRange().getValues();
  if (qRows.length <= 1) return jsonResponse([]);

  const headers = qRows[0].map(h => String(h || "").trim().toLowerCase());
  const questions = [];
  for (let i = 1; i < qRows.length; i++) {
    const row = qRows[i];
    if (!row[0] && !row[4]) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      if (h) obj[h] = row[idx];
    });
    if (!obj.group) obj.group = "Miscellaneous";
    if (!obj.subject) obj.subject = "General";
    questions.push(obj);
  }
  return jsonResponse(questions);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let data = {};
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ status: "error", message: "Invalid JSON payload" });
  }

  const action = String(data.action || "").trim();

  // 1. Register Student
  if (action === "registerStudent") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.STUDENTS, ["Student ID", "Name", "DOB", "Email", "Created At"]);
    sheet.appendRow([data.id, data.name, data.dob, data.email || "", new Date().toISOString()]);
    return jsonResponse({ status: "ok", id: data.id });
  }

  // 2. Assign Test
  if (action === "assignTest") {
    const sheet = getOrCreateSheet(ss, SHEET_NAMES.ASSIGNMENTS, [
      "Student ID", "Student Name", "Paper ID", "Paper Title", "Status",
      "Attempt Date", "Main Score", "Reattempt 1", "Reattempt 2", "Reattempt 3"
    ]);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(data.studentId).trim() &&
          String(rows[i][2]).trim() === String(data.paperId).trim()) {
        return jsonResponse({ status: "exists" });
      }
    }
    sheet.appendRow([
      data.studentId, data.studentName || "", data.paperId, data.paperTitle || data.paperId,
      "NOT_ATTEMPTED", "", "", "", "", ""
    ]);
    return jsonResponse({ status: "assigned" });
  }

  // 3. Submit Result + Per-Question Marked Responses
  if (action === "submitResult") {
    const resSheet = getOrCreateSheet(ss, SHEET_NAMES.RESULTS, [
      "Timestamp", "Student ID", "Student Name", "Test ID", "Test Title",
      "Attempt Label", "Attempt Number", "Attempt Date", "Score", "Main Score",
      "Accuracy", "Details JSON", "Question Responses JSON"
    ]);

    const responsesJson = JSON.stringify({
      userAnswers: data.userAnswers || (data.details && data.details.userAnswers) || {},
      userStatus: data.userStatus || (data.details && data.details.userStatus) || []
    });

    resSheet.appendRow([
      new Date().toISOString(),
      data.studentId || "",
      data.studentName || "",
      data.testId || "",
      data.testTitle || "",
      data.attemptLabel || "Main-Test",
      data.attemptNumber || 1,
      data.attemptDate || "",
      data.score !== undefined ? data.score : "",
      data.mainScore !== undefined ? data.mainScore : "",
      data.accuracy || "0.0",
      JSON.stringify(data.details || {}),
      responsesJson
    ]);

    // Also update Assignments summary row
    const assSheet = getOrCreateSheet(ss, SHEET_NAMES.ASSIGNMENTS, [
      "Student ID", "Student Name", "Paper ID", "Paper Title", "Status",
      "Attempt Date", "Main Score", "Reattempt 1", "Reattempt 2", "Reattempt 3"
    ]);
    const assRows = assSheet.getDataRange().getValues();
    for (let i = 1; i < assRows.length; i++) {
      if (String(assRows[i][0]).trim() === String(data.studentId).trim() &&
          String(assRows[i][2]).trim() === String(data.testId).trim()) {
        const r = i + 1;
        assSheet.getRange(r, 5).setValue("ATTEMPTED");
        assSheet.getRange(r, 6).setValue(data.attemptDate || "");
        if (data.mainScore !== null && data.mainScore !== undefined) assSheet.getRange(r, 7).setValue(data.mainScore);
        if (data.reattempt1Score !== null && data.reattempt1Score !== undefined) assSheet.getRange(r, 8).setValue(data.reattempt1Score);
        if (data.reattempt2Score !== null && data.reattempt2Score !== undefined) assSheet.getRange(r, 9).setValue(data.reattempt2Score);
        if (data.reattempt3Score !== null && data.reattempt3Score !== undefined) assSheet.getRange(r, 10).setValue(data.reattempt3Score);
        break;
      }
    }
    return jsonResponse({ status: "submitted" });
  }

  // 4. Save or Update Question from Admin Portal
  if (action === "saveQuestion") {
    const qSheet = getOrCreateSheet(ss, SHEET_NAMES.QUESTIONS, [
      "test_name", "q_id", "section", "type", "question_text",
      "option_a", "option_b", "option_c", "option_d", "correct_ans",
      "explanation", "positive_marks", "negative_marks", "duration_mins",
      "svg_code", "group", "subject"
    ]);
    const rows = qSheet.getDataRange().getValues();
    let targetRow = -1;

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(data.test_name).trim() &&
          String(rows[i][1]).trim() === String(data.q_id).trim()) {
        targetRow = i + 1;
        break;
      }
    }

    const rowValues = [
      String(data.test_name || "").trim(),
      Number(data.q_id) || 1,
      String(data.section || "General").trim(),
      String(data.type || "MCQ").trim(),
      String(data.question_text || ""),
      String(data.option_a || ""),
      String(data.option_b || ""),
      String(data.option_c || ""),
      String(data.option_d || ""),
      String(data.correct_ans || "").trim(),
      String(data.explanation || ""),
      data.positive_marks !== undefined && data.positive_marks !== "" ? Number(data.positive_marks) : 1,
      data.negative_marks !== undefined && data.negative_marks !== "" ? Number(data.negative_marks) : 0,
      Number(data.duration_mins) || 40,
      String(data.svg_code || ""),
      String(data.group || "Miscellaneous").trim(),
      String(data.subject || "General").trim()
    ];

    if (targetRow > 0) {
      qSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      qSheet.appendRow(rowValues);
    }
    return jsonResponse({ status: "saved", q_id: rowValues[1] });
  }

  // 5. Update Group/Subject/Duration across all rows of a Test
  if (action === "updateTestMeta") {
    const qSheet = getOrCreateSheet(ss, SHEET_NAMES.QUESTIONS, [
      "test_name", "q_id", "section", "type", "question_text",
      "option_a", "option_b", "option_c", "option_d", "correct_ans",
      "explanation", "positive_marks", "negative_marks", "duration_mins",
      "svg_code", "group", "subject"
    ]);
    const rows = qSheet.getDataRange().getValues();
    let updatedCount = 0;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(data.test_name).trim()) {
        const r = i + 1;
        if (data.duration_mins) qSheet.getRange(r, 14).setValue(Number(data.duration_mins));
        if (data.group) qSheet.getRange(r, 16).setValue(String(data.group).trim());
        if (data.subject) qSheet.getRange(r, 17).setValue(String(data.subject).trim());
        updatedCount++;
      }
    }
    return jsonResponse({ status: "updated", rowsUpdated: updatedCount });
  }

  // 6. Delete Question
  if (action === "deleteQuestion") {
    const qSheet = ss.getSheetByName(SHEET_NAMES.QUESTIONS);
    if (!qSheet) return jsonResponse({ status: "not_found" });
    const rows = qSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).trim() === String(data.test_name).trim() &&
          String(rows[i][1]).trim() === String(data.q_id).trim()) {
        qSheet.deleteRow(i + 1);
        return jsonResponse({ status: "deleted" });
      }
    }
    return jsonResponse({ status: "not_found" });
  }

  // 7. Save Scheduled Event or Reminder (Admin or Student)
  if (action === "saveEvent") {
    const evSheet = getOrCreateSheet(ss, SHEET_NAMES.EVENTS, [
      "event_id", "created_by", "target_student_id", "title", "type",
      "due_date", "notify_email", "notes", "reminder_sent"
    ]);
    const eventId = data.eventId || ("EVT-" + Date.now());
    evSheet.appendRow([
      eventId,
      String(data.createdBy || "ADMIN").trim(),
      String(data.targetStudentId || "ALL").trim(),
      String(data.title || "").trim(),
      String(data.type || "REMINDER").trim(),
      String(data.dueDate || "").trim(),
      String(data.notifyEmail || "").trim(),
      String(data.notes || "").trim(),
      "FALSE"
    ]);
    return jsonResponse({ status: "event_saved", eventId: eventId });
  }

  // 8. Delete Scheduled Event
  if (action === "deleteEvent") {
    const evSheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
    if (!evSheet) return jsonResponse({ status: "not_found" });
    const rows = evSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).trim() === String(data.eventId).trim()) {
        evSheet.deleteRow(i + 1);
        return jsonResponse({ status: "deleted" });
      }
    }
    return jsonResponse({ status: "not_found" });
  }

  return jsonResponse({ status: "unknown_action", action: action });
}

function dispatchDueReminders(ss) {
  const evSheet = getOrCreateSheet(ss, SHEET_NAMES.EVENTS, [
    "event_id", "created_by", "target_student_id", "title", "type",
    "due_date", "notify_email", "notes", "reminder_sent"
  ]);
  const rows = evSheet.getDataRange().getValues();
  const now = new Date();
  const next24h = new Date(now.getTime() + 24 * 60 * 60 * 1000);
  let sentCount = 0;

  for (let i = 1; i < rows.length; i++) {
    const alreadySent = String(rows[i][8] || "FALSE").toUpperCase() === "TRUE";
    const email = String(rows[i][6] || "").trim();
    const dueStr = String(rows[i][5] || "").trim();
    if (alreadySent || !email || !dueStr) continue;

    const dueTime = new Date(dueStr);
    if (!isNaN(dueTime.getTime()) && dueTime >= now && dueTime <= next24h) {
      const title = String(rows[i][3] || "Upcoming Deadline");
      const type = String(rows[i][4] || "REMINDER");
      const notes = String(rows[i][7] || "");

      MailApp.sendEmail({
        to: email,
        subject: `[Olympiad Portal Reminder] ${type}: ${title}`,
        body: `Hello,\n\nThis is an automated reminder from the Educational Test & Assessment Portal.\n\n` +
              `Event: ${title}\nCategory: ${type}\nScheduled Date/Time: ${dueStr}\n` +
              (notes ? `Notes: ${notes}\n` : "") +
              `\nLog in to your portal to view full details.`
      });

      evSheet.getRange(i + 1, 9).setValue("TRUE");
      sentCount++;
    }
  }

  return jsonResponse({ status: "ok", remindersSent: sentCount, checkedAt: now.toISOString() });
}

function formatDateISO(val) {
  if (!val) return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, "0");
    const d = String(val.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return String(val).trim();
}
