/**
 * Teacher Kris English — Google Sheets Live Sync, Email OTP Verification,
 * Dual Branded HTML Reports & Automated Follow-Up Engine for Undecided Leads
 * (with Complete Follow-Up Reports to Teacher Kris & Owner)
 *
 * Setup (1 minuto):
 * 1. Open your Google Sheet -> Extensions -> Apps Script -> paste this entire file -> Save.
 * 2. Select `setupCompleteAutomation` in the top toolbar and click Run (accept Google permissions once).
 *    This creates missing Follow-Up columns/tabs AND activates the daily 10:00 AM automatic follow-up trigger.
 * 3. Click Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 * 4. Copy the Web App URL (https://script.google.com/macros/s/.../exec) and paste it in Admin -> Sync
 *    (or send it to embed permanently into index.html for all visitors).
 */
const TEACHER_EMAIL = 'krisbelle1984@gmail.com';
const OWNER_COPY_EMAIL = 'arciajose305@gmail.com';
const SITE_URL = 'https://arciajose305-cpu.github.io/teacher-kris-english/';
const WHATSAPP_NUMBER = '50760397563';
const WHATSAPP_DISPLAY = '+507 6039-7563';

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || 'getSchedule';

  if (action === 'getSchedule') {
    const sheet = ss.getSheetByName('Available_Schedule');
    const rows = sheet ? sheet.getDataRange().getValues() : [];
    const schedule = [];
    for (let i = 1; i < rows.length; i++) {
      const [dateVal, dayName, timeSlot, serviceTypes, status, spots, notes] = rows[i];
      if (!dateVal || !timeSlot) continue;
      const dateStr = (dateVal instanceof Date)
        ? Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(dateVal).trim();
      schedule.push({
        date: dateStr,
        dayName: String(dayName || ''),
        time: String(timeSlot).trim(),
        serviceTypes: String(serviceTypes || 'Courses & Private Tutoring'),
        status: String(status || 'Available').trim(),
        spots: Number(spots || 1),
        notes: String(notes || '')
      });
    }
    return jsonResponse({ ok: true, schedule: schedule });
  }

  if (action === 'sendVerificationCode') {
    const email = String(params.email || '').trim().toLowerCase();
    const lang = String(params.lang || 'es').toLowerCase() === 'en' ? 'en' : 'es';
    const name = String(params.name || '').trim();
    if (!email || email.indexOf('@') === -1) {
      return jsonResponse({ ok: false, error: 'Invalid email address.' });
    }
    const code = issueAndSendOtp_(email, name, lang);
    return jsonResponse({ ok: true, sent: true, expiresMinutes: 15, masked: maskEmail_(email) });
  }

  if (action === 'verifyCode') {
    const email = String(params.email || '').trim().toLowerCase();
    const code = String(params.code || '').trim();
    const verified = checkOtp_(email, code);
    return jsonResponse({ ok: verified, verified: verified });
  }

  if (action === 'getDashboardData') {
    return jsonResponse({
      ok: true,
      tests: readTabAsObjects(ss.getSheetByName('Test_Results')),
      bookings: readTabAsObjects(ss.getSheetByName('Bookings_Agenda')),
      chats: readTabAsObjects(ss.getSheetByName('FollowUp_CRM_Chats'))
    });
  }

  if (action === 'getStudentsAndHomeworks') {
    ensureSheetSchema_(ss);
    return jsonResponse({
      ok: true,
      students: readTabAsObjects(ss.getSheetByName('Student_Users')),
      homeworks: readTabAsObjects(ss.getSheetByName('Student_Homeworks'))
    });
  }

  return jsonResponse({ ok: true, message: 'Teacher Kris Sync, OTP & Follow-Up API is online.' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    if (payload.type === 'send_verification_code') {
      const email = String(payload.clientEmail || '').trim().toLowerCase();
      const lang = String(payload.uiLang || 'es').toLowerCase() === 'en' ? 'en' : 'es';
      const name = String(payload.studentName || '').trim();
      if (!email || email.indexOf('@') === -1) {
        return jsonResponse({ ok: false, error: 'Invalid email address.' });
      }
      issueAndSendOtp_(email, name, lang, payload.code);
      return jsonResponse({ ok: true, sent: true, expiresMinutes: 15 });
    }

    if (payload.type === 'test_result') {
      ensureSheetSchema_(ss);
      const sheet = ss.getSheetByName('Test_Results');
      if (sheet) {
        sheet.appendRow([
          now,
          payload.recordId || ('TST-' + Date.now()),
          payload.studentName || '',
          payload.clientEmail || '',
          payload.whatsapp || '',
          payload.ageGroup || '',
          (payload.uiLang || 'en').toUpperCase(),
          payload.scoreText || '',
          payload.percentage + '%',
          payload.cefrLabel || '',
          payload.grammarScore || '',
          payload.listeningScore || '',
          payload.vocabReadingScore || '',
          payload.detailedSummary || '',
          'New Lead',
          payload.recommendation || '',
          payload.clientEmail ? 'Sent' : 'No Email',
          'Sent (' + getRecipientList_(payload.teacherEmail, payload.ownerEmail).join(', ') + ')',
          0,
          ''
        ]);
      }

      // 1. Automatic themed HTML report to the client
      if (payload.clientEmail && payload.clientHtmlEmail) {
        const clientSubject = payload.uiLang === 'es'
          ? 'Tu Resultado Oficial del Test de Inglés (' + payload.cefrCode + ') — Teacher Kris English'
          : 'Your Official English Level Test Result (' + payload.cefrCode + ') — Teacher Kris English';
        MailApp.sendEmail({
          to: payload.clientEmail,
          subject: clientSubject,
          htmlBody: payload.clientHtmlEmail,
          name: 'Teacher Kris English'
        });
      }

      // 2. Automatic detailed diagnostic copy to Teacher Kris & Owner email
      if (payload.teacherHtmlEmail) {
        const recipients = getRecipientList_(payload.teacherEmail, payload.ownerEmail);
        MailApp.sendEmail({
          to: recipients[0],
          cc: recipients.slice(1).join(','),
          subject: '[Nuevo Test ' + payload.cefrCode + '] ' + payload.studentName + ' — ' + payload.scoreText,
          htmlBody: payload.teacherHtmlEmail,
          replyTo: payload.clientEmail || TEACHER_EMAIL,
          name: 'Teacher Kris Platform'
        });
      }

      return jsonResponse({ ok: true, saved: 'Test_Results', emailsSent: true });
    }

    if (payload.type === 'booking') {
      const sheet = ss.getSheetByName('Bookings_Agenda');
      if (sheet) {
        sheet.appendRow([
          now,
          payload.bookingId || ('BKG-' + Date.now()),
          payload.studentName || '',
          payload.clientEmail || '',
          payload.whatsapp || '',
          payload.serviceType || '',
          payload.programAge || '',
          payload.cefrLevel || '',
          payload.classFormat || '',
          payload.selectedDate || '',
          payload.selectedTime || '',
          payload.notes || '',
          'Pending',
          'Booked via Website Agenda'
        ]);
      }

      // Mark matching test lead as Booked so automated undecided follow-ups stop
      markLeadConvertedByEmail_(ss, payload.clientEmail);

      // Decrement available slot spots
      const schedSheet = ss.getSheetByName('Available_Schedule');
      if (schedSheet) {
        const data = schedSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          const dStr = (data[i][0] instanceof Date)
            ? Utilities.formatDate(data[i][0], tz, 'yyyy-MM-dd')
            : String(data[i][0]).trim();
          if (dStr === payload.selectedDate && String(data[i][2]).trim() === payload.selectedTime) {
            const left = Math.max(0, Number(data[i][5] || 1) - 1);
            schedSheet.getRange(i + 1, 6).setValue(left);
            if (left === 0) schedSheet.getRange(i + 1, 5).setValue('Booked');
            break;
          }
        }
      }

      if (payload.clientEmail && payload.clientHtmlEmail) {
        MailApp.sendEmail({
          to: payload.clientEmail,
          subject: payload.uiLang === 'es'
            ? 'Reserva Recibida: ' + payload.selectedDate + ' (' + payload.selectedTime + ') — Teacher Kris'
            : 'Booking Received: ' + payload.selectedDate + ' (' + payload.selectedTime + ') — Teacher Kris',
          htmlBody: payload.clientHtmlEmail,
          name: 'Teacher Kris English'
        });
      }

      if (payload.teacherHtmlEmail) {
        const recipients = getRecipientList_(payload.teacherEmail, payload.ownerEmail);
        MailApp.sendEmail({
          to: recipients[0],
          cc: recipients.slice(1).join(','),
          subject: '[Nueva Reserva Agenda] ' + payload.studentName + ' — ' + payload.selectedDate + ' ' + payload.selectedTime,
          htmlBody: payload.teacherHtmlEmail,
          replyTo: payload.clientEmail || TEACHER_EMAIL,
          name: 'Teacher Kris Platform'
        });
      }

      return jsonResponse({ ok: true, saved: 'Bookings_Agenda', emailsSent: true });
    }

    if (payload.type === 'send_manual_followup') {
      ensureSheetSchema_(ss);
      const email = String(payload.clientEmail || '').trim();
      const stage = Number(payload.stage || 1);
      const lang = String(payload.uiLang || 'es').toLowerCase() === 'en' ? 'en' : 'es';
      const studentName = payload.studentName || 'Estudiante';
      const cefrLabel = payload.cefrLabel || 'A2';
      const whatsapp = payload.whatsapp || '';
      if (email && email.indexOf('@') > -1) {
        sendFollowUpEmail_(email, studentName, cefrLabel, lang, stage);
        updateFollowUpStageByRecord_(ss, payload.recordId, stage, now);
        logFollowUpToSheet_(ss, now, payload.recordId || '', studentName, email, whatsapp, cefrLabel, stage, 'Manual', true);
        sendTeacherManualFollowUpCopy_(ss, {
          recordId: payload.recordId || '',
          studentName: studentName,
          clientEmail: email,
          whatsapp: whatsapp,
          cefrLabel: cefrLabel,
          stage: stage,
          sentAt: now
        });
      }
      return jsonResponse({ ok: true, followUpSent: true, teacherNotified: true, stage: stage });
    }

    if (payload.type === 'run_followups_now') {
      const result = runAutomatedFollowUps();
      return jsonResponse({ ok: true, sentCount: result.sentCount, pendingCount: result.pendingCount, teacherReportSent: result.teacherReportSent });
    }

    if (payload.type === 'chat_log') {
      const sheet = ss.getSheetByName('FollowUp_CRM_Chats');
      if (sheet) {
        sheet.appendRow([
          now,
          (payload.channel || 'AI').toUpperCase(),
          (payload.lang || 'EN').toUpperCase(),
          payload.sender || 'Client',
          payload.message || '',
          'Active Chat',
          'Review in Admin'
        ]);
      }
      return jsonResponse({ ok: true, saved: 'FollowUp_CRM_Chats' });
    }

    if (payload.type === 'followup_update') {
      const sheet = ss.getSheetByName('Test_Results');
      if (sheet) {
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][1]) === String(payload.recordId)) {
            sheet.getRange(i + 1, 15).setValue(payload.status || 'Contacted');
            sheet.getRange(i + 1, 16).setValue(payload.notes || '');
            break;
          }
        }
      }
      return jsonResponse({ ok: true, updated: true });
    }

    if (payload.type === 'add_schedule_slot') {
      const sheet = ss.getSheetByName('Available_Schedule');
      if (sheet) {
        sheet.appendRow([
          payload.date,
          payload.dayName || '',
          payload.time,
          payload.serviceTypes || 'Courses & Private Tutoring',
          'Available',
          Number(payload.spots || 1),
          payload.notes || 'Added from Admin Panel'
        ]);
      }
      return jsonResponse({ ok: true, saved: 'Available_Schedule' });
    }

    if (payload.type === 'create_student') {
      ensureSheetSchema_(ss);
      const sheet = ss.getSheetByName('Student_Users');
      if (sheet) {
        sheet.appendRow([
          now,
          payload.username || '',
          payload.pass || '',
          payload.label || payload.username || '',
          payload.level || 'General',
          payload.studentEmail || '',
          payload.createdBy || 'Admin'
        ]);
      }
      if (payload.studentEmail && String(payload.studentEmail).indexOf('@') > -1) {
        sendStudentWelcomeEmail_(payload.studentEmail, payload.label || payload.username, payload.username, payload.pass, payload.level || 'General');
      }
      return jsonResponse({ ok: true, saved: 'Student_Users' });
    }

    if (payload.type === 'delete_student') {
      const sheet = ss.getSheetByName('Student_Users');
      if (sheet) {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][1]).toLowerCase() === String(payload.username || '').toLowerCase()) {
            sheet.deleteRow(i + 1);
          }
        }
      }
      return jsonResponse({ ok: true, deleted: 'Student_Users' });
    }

    if (payload.type === 'assign_homework') {
      ensureSheetSchema_(ss);
      const sheet = ss.getSheetByName('Student_Homeworks');
      if (sheet) {
        sheet.appendRow([
          now,
          payload.id || ('HW-' + Date.now()),
          payload.studentUsername || '',
          payload.studentName || '',
          payload.studentEmail || '',
          payload.skill || '',
          payload.level || '',
          payload.title || '',
          payload.instructions || '',
          payload.docsUrl || '',
          payload.fileName || '',
          JSON.stringify(payload.interactiveItems || []),
          JSON.stringify(payload.studyLesson || null),
          'Pending',
          '',
          '{}',
          payload.assignedBy || 'Admin',
          '',
          0
        ]);
      }
      sendHomeworkNotificationEmails_(ss, payload, 'assigned', now);
      return jsonResponse({ ok: true, saved: 'Student_Homeworks', emailsSent: true });
    }

    if (payload.type === 'submit_homework') {
      ensureSheetSchema_(ss);
      const sheet = ss.getSheetByName('Student_Homeworks');
      if (sheet) {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][1]) === String(payload.id)) {
            sheet.getRange(i + 1, 14).setValue('Completed');
            sheet.getRange(i + 1, 15).setValue(payload.studentScore || 'Entregada');
            sheet.getRange(i + 1, 16).setValue(JSON.stringify(payload.studentPicks || {}));
            if (!payload.studentEmail && rows[i][4]) payload.studentEmail = String(rows[i][4]);
            if (!payload.title && rows[i][7]) payload.title = String(rows[i][7]);
            if (!payload.skill && rows[i][5]) payload.skill = String(rows[i][5]);
            if (!payload.studentName && rows[i][3]) payload.studentName = String(rows[i][3]);
            break;
          }
        }
      }
      sendHomeworkNotificationEmails_(ss, payload, 'completed', now);
      return jsonResponse({ ok: true, updated: 'Student_Homeworks', emailsSent: true });
    }

    if (payload.type === 'delete_homework') {
      const sheet = ss.getSheetByName('Student_Homeworks');
      if (sheet) {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][1]) === String(payload.id || '')) {
            sheet.deleteRow(i + 1);
          }
        }
      }
      return jsonResponse({ ok: true, deleted: 'Student_Homeworks' });
    }

    if (payload.type === 'send_homework_followup') {
      ensureSheetSchema_(ss);
      const sheet = ss.getSheetByName('Student_Homeworks');
      if (sheet) {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][1]) === String(payload.id)) {
            const count = Number(rows[i][18] || 0) + 1;
            sheet.getRange(i + 1, 18).setValue(now);
            sheet.getRange(i + 1, 19).setValue(count);
            break;
          }
        }
      }
      sendHomeworkNotificationEmails_(ss, payload, 'reminder', now);
      return jsonResponse({ ok: true, reminderSent: true });
    }

    return jsonResponse({ ok: false, error: 'Unknown payload type' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/* =========================================================================
   EMAIL OTP VERIFICATION ENGINE
   ========================================================================= */
function issueAndSendOtp_(email, name, lang, providedCode) {
  const code = (providedCode && /^\d{6}$/.test(String(providedCode)))
    ? String(providedCode)
    : String(Math.floor(100000 + Math.random() * 900000));

  const cache = CacheService.getScriptCache();
  cache.put('otp_' + email, code, 900); // 15 minutes

  const es = lang === 'es';
  const greeting = es
    ? (name ? 'Hola, ' + escapeHtml_(name) + ':' : '¡Hola!')
    : (name ? 'Hello ' + escapeHtml_(name) + ',' : 'Hello!');
  const subject = es
    ? 'Tu código de verificación (' + code + ') — Teacher Kris English'
    : 'Your verification code (' + code + ') — Teacher Kris English';

  const htmlBody = `
    <div style="margin:0;padding:28px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:540px;margin:0 auto;background:#ffffff;border-radius:18px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1d5b79 55%,#1f7a5c 100%);padding:24px 28px;color:#ffffff">
          <div style="font-size:12px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.85">Teacher Kris English</div>
          <h2 style="margin:6px 0 0;font-size:21px">${es ? 'Verificación de Correo Electrónico' : 'Email Address Verification'}</h2>
        </div>
        <div style="padding:28px">
          <p style="margin:0 0 14px;font-size:15px">${greeting}</p>
          <p style="margin:0 0 20px;font-size:14px;color:#475569;line-height:1.6">
            ${es
              ? 'Usa el siguiente código de 6 dígitos para confirmar tu correo electrónico y recibir automáticamente tu informe de nivel CEFR:'
              : 'Use the 6-digit code below to confirm your email address and receive your official CEFR level report automatically:'}
          </p>
          <div style="text-align:center;background:#f0fdf4;border:1.5px solid #86efac;border-radius:14px;padding:18px;margin-bottom:20px">
            <span style="font-size:32px;font-weight:800;letter-spacing:8px;color:#14532d;font-family:monospace">${code}</span>
          </div>
          <p style="margin:0;font-size:12px;color:#64748b">
            ${es
              ? 'Este código vence en 15 minutos. Si no solicitaste esta verificación, puedes ignorar este mensaje.'
              : 'This code expires in 15 minutes. If you did not request this verification, you may safely ignore this email.'}
          </p>
        </div>
      </div>
    </div>`;

  MailApp.sendEmail({
    to: email,
    subject: subject,
    htmlBody: htmlBody,
    name: 'Teacher Kris English'
  });

  return code;
}

function checkOtp_(email, code) {
  const cache = CacheService.getScriptCache();
  const stored = cache.get('otp_' + email);
  return Boolean(stored && stored === code);
}

/* =========================================================================
   ONE-CLICK SETUP & AUTOMATED FOLLOW-UP DRIP FOR UNDECIDED CLIENTS (DAY 2, 5, 10)
   + COMPLETE FOLLOW-UP REPORTS TO TEACHER KRIS & OWNER
   ========================================================================= */
function setupCompleteAutomation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetSchema_(ss);
  setupDailyFollowUpTrigger();
  Logger.log('✅ Teacher Kris English: Esquema de hojas actualizado y trigger diario de seguimiento (10:00 AM) activado.');
  return { ok: true, message: 'Schema updated & daily 10:00 AM follow-up trigger installed.' };
}

function setupDailyFollowUpTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'runAutomatedFollowUps') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runAutomatedFollowUps')
    .timeBased()
    .everyDays(1)
    .atHour(10)
    .create();
}

function runAutomatedFollowUps() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetSchema_(ss);
  const testSheet = ss.getSheetByName('Test_Results');
  if (!testSheet) return { sentCount: 0, pendingCount: 0, teacherReportSent: false };

  const bookedEmails = getBookedEmailsSet_(ss);
  const data = testSheet.getDataRange().getValues();
  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const nowStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  const sentToday = [];
  const pendingLeads = [];

  const skipStatuses = ['enrolled', 'booked', 'purchased', 'closed', 'unsubscribed'];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const createdRaw = row[0];
    const recordId = String(row[1] || '').trim();
    const studentName = String(row[2] || '').trim();
    const clientEmail = String(row[3] || '').trim().toLowerCase();
    const whatsapp = String(row[4] || '').trim();
    const uiLang = String(row[6] || 'ES').toLowerCase() === 'en' ? 'en' : 'es';
    const scoreText = String(row[7] || '').trim();
    const cefrLabel = String(row[9] || 'English').trim();
    const status = String(row[14] || 'New Lead').trim().toLowerCase();
    const stage = Number(row[18] || 0);

    if (!clientEmail || clientEmail.indexOf('@') === -1) continue;
    if (skipStatuses.indexOf(status) !== -1) continue;
    if (bookedEmails[clientEmail]) {
      testSheet.getRange(i + 1, 15).setValue('Booked');
      continue;
    }

    const createdDate = (createdRaw instanceof Date) ? createdRaw : new Date(createdRaw);
    if (isNaN(createdDate.getTime())) continue;
    const daysSince = Math.max(0, Math.floor((now.getTime() - createdDate.getTime()) / (1000 * 60 * 60 * 24)));

    let nextStage = 0;
    if (stage === 0 && daysSince >= 2) nextStage = 1;
    else if (stage === 1 && daysSince >= 5) nextStage = 2;
    else if (stage === 2 && daysSince >= 10) nextStage = 3;

    if (nextStage > 0) {
      sendFollowUpEmail_(clientEmail, studentName || 'Student', cefrLabel, uiLang, nextStage);
      testSheet.getRange(i + 1, 19).setValue(nextStage);
      testSheet.getRange(i + 1, 20).setValue(nowStr);
      testSheet.getRange(i + 1, 15).setValue('Auto Follow-Up #' + nextStage);
      logFollowUpToSheet_(ss, nowStr, recordId, studentName || 'Student', clientEmail, whatsapp, cefrLabel, nextStage, 'Auto (Día ' + daysSince + ')', true);
      sentToday.push({
        recordId: recordId,
        studentName: studentName || 'Student',
        clientEmail: clientEmail,
        whatsapp: whatsapp,
        scoreText: scoreText,
        cefrLabel: cefrLabel,
        stage: nextStage,
        daysSince: daysSince
      });
    } else {
      const nextTargetDay = stage === 0 ? 2 : (stage === 1 ? 5 : (stage === 2 ? 10 : null));
      pendingLeads.push({
        recordId: recordId,
        studentName: studentName || 'Student',
        clientEmail: clientEmail,
        whatsapp: whatsapp,
        scoreText: scoreText,
        cefrLabel: cefrLabel,
        stage: stage,
        daysSince: daysSince,
        nextTargetDay: nextTargetDay
      });
    }
  }

  // Also check pending student homeworks (> 1 day old) for automatic reminders
  const pendingHomeworks = [];
  const hwSheet = ss.getSheetByName('Student_Homeworks');
  if (hwSheet) {
    const hwRows = hwSheet.getDataRange().getValues();
    for (let j = 1; j < hwRows.length; j++) {
      const hwRow = hwRows[j];
      const hwStatus = String(hwRow[13] || 'Pending').trim().toLowerCase();
      if (hwStatus === 'completed') continue;
      const hwCreated = (hwRow[0] instanceof Date) ? hwRow[0] : new Date(hwRow[0]);
      const hwDays = isNaN(hwCreated.getTime()) ? 0 : Math.max(0, Math.floor((now.getTime() - hwCreated.getTime()) / (1000 * 60 * 60 * 24)));
      const hwInfo = {
        id: String(hwRow[1] || ''),
        studentUsername: String(hwRow[2] || ''),
        studentName: String(hwRow[3] || ''),
        studentEmail: String(hwRow[4] || ''),
        skill: String(hwRow[5] || ''),
        level: String(hwRow[6] || ''),
        title: String(hwRow[7] || ''),
        daysSince: hwDays
      };
      pendingHomeworks.push(hwInfo);
      if (hwDays >= 2 && hwInfo.studentEmail && hwInfo.studentEmail.indexOf('@') > -1 && Number(hwRow[18] || 0) < 2) {
        sendHomeworkNotificationEmails_(ss, hwInfo, 'reminder', nowStr);
        hwSheet.getRange(j + 1, 18).setValue(nowStr);
        hwSheet.getRange(j + 1, 19).setValue(Number(hwRow[18] || 0) + 1);
      }
    }
  }

  let teacherReportSent = false;
  if (sentToday.length > 0 || pendingLeads.length > 0 || pendingHomeworks.length > 0) {
    sendTeacherFollowUpDigest_(ss, sentToday, pendingLeads, nowStr, pendingHomeworks);
    teacherReportSent = true;
  }

  return { sentCount: sentToday.length, pendingCount: pendingLeads.length, pendingHwCount: pendingHomeworks.length, teacherReportSent: teacherReportSent };
}

function sendTeacherFollowUpDigest_(ss, sentToday, pendingLeads, nowStr, pendingHomeworks) {
  const recipients = getRecipientList_(TEACHER_EMAIL, OWNER_COPY_EMAIL);
  const sheetUrl = ss.getUrl();
  const hwList = Array.isArray(pendingHomeworks) ? pendingHomeworks : [];

  const buildRowsHtml = (list, isSent) => {
    if (!list.length) {
      return '<tr><td colspan="6" style="padding:12px;color:#64748b;text-align:center">Sin registros en esta categoría hoy.</td></tr>';
    }
    return list.map(item => {
      const waDigits = String(item.whatsapp || '').replace(/\D/g, '');
      const waLink = waDigits
        ? '<a href="https://wa.me/' + waDigits + '?text=' + encodeURIComponent('Hola ' + item.studentName + ', soy Teacher Kris. Te escribo para apoyarte con tu plan de inglés nivel ' + item.cefrLabel + '.') + '" style="color:#15803d;font-weight:700;text-decoration:none">WhatsApp →</a>'
        : '<span style="color:#94a3b8">Sin WA</span>';
      const stageBadge = isSent
        ? '<span style="background:#dcfce7;color:#166534;padding:3px 8px;border-radius:99px;font-weight:700;font-size:12px">Enviado #' + item.stage + '</span>'
        : '<span style="background:#fef3c7;color:#92400e;padding:3px 8px;border-radius:99px;font-weight:700;font-size:12px">Etapa #' + item.stage + (item.nextTargetDay ? ' (Próx: Día ' + item.nextTargetDay + ')' : ' (Ciclo completo)') + '</span>';
      return '<tr style="border-bottom:1px solid #e2e8f0">'
        + '<td style="padding:10px 8px"><strong>' + escapeHtml_(item.studentName) + '</strong><br><span style="font-size:11px;color:#64748b">' + escapeHtml_(item.recordId) + '</span></td>'
        + '<td style="padding:10px 8px;font-size:12px"><a href="mailto:' + escapeHtml_(item.clientEmail) + '" style="color:#0369a1">' + escapeHtml_(item.clientEmail) + '</a></td>'
        + '<td style="padding:10px 8px;font-size:12px">' + escapeHtml_(item.cefrLabel) + (item.scoreText ? ' (' + escapeHtml_(item.scoreText) + ')' : '') + '</td>'
        + '<td style="padding:10px 8px;font-size:12px">Día ' + item.daysSince + '</td>'
        + '<td style="padding:10px 8px">' + stageBadge + '</td>'
        + '<td style="padding:10px 8px;font-size:12px">' + waLink + '</td>'
        + '</tr>';
    }).join('');
  };

  const hwRowsHtml = hwList.length
    ? hwList.map(h => '<tr style="border-bottom:1px solid #e2e8f0"><td style="padding:8px"><strong>' + escapeHtml_(h.studentName || h.studentUsername) + '</strong></td><td style="padding:8px;font-size:12px">' + escapeHtml_(h.studentEmail || 'Sin correo') + '</td><td style="padding:8px;font-size:12px">' + escapeHtml_(h.skill) + ' • ' + escapeHtml_(h.title) + '</td><td style="padding:8px;font-size:12px">Día ' + h.daysSince + '</td></tr>').join('')
    : '<tr><td colspan="4" style="padding:10px;color:#64748b;text-align:center">Todos los estudiantes están al día con sus tareas.</td></tr>';

  const subject = '[Seguimiento Diario] ' + sentToday.length + ' enviado(s) • ' + pendingLeads.length + ' sin comprar • ' + hwList.length + ' tareas pendientes — Teacher Kris';
  const htmlBody = `
    <div style="margin:0;padding:24px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:740px;margin:0 auto;background:#ffffff;border-radius:18px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1d5b79 58%,#1f7a5c 100%);padding:24px 28px;color:#ffffff">
          <div style="font-size:12px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.85">Teacher Kris English • CRM Automático</div>
          <h2 style="margin:6px 0 4px;font-size:21px">Reporte de Seguimiento — Clientes y Estudiantes</h2>
          <div style="font-size:13px;opacity:0.9">Generado el ${escapeHtml_(nowStr)} • ${sentToday.length} seguimientos enviados • ${pendingLeads.length} leads pendientes • ${hwList.length} tareas pendientes</div>
        </div>
        <div style="padding:24px">
          <h3 style="margin:0 0 10px;font-size:15px;color:#14532d">1. Seguimientos Automáticos Enviados Hoy (${sentToday.length})</h3>
          <table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:24px">
            <thead>
              <tr style="background:#f8fafc;text-align:left;border-bottom:2px solid #cbd5e1;font-size:12px;color:#475569">
                <th style="padding:8px">Estudiante</th>
                <th style="padding:8px">Correo</th>
                <th style="padding:8px">Nivel</th>
                <th style="padding:8px">Antigüedad</th>
                <th style="padding:8px">Estado</th>
                <th style="padding:8px">Acción</th>
              </tr>
            </thead>
            <tbody>${buildRowsHtml(sentToday, true)}</tbody>
          </table>

          <h3 style="margin:0 0 10px;font-size:15px;color:#92400e">2. Otros Clientes sin Comprar / Reservar (${pendingLeads.length})</h3>
          <table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:24px">
            <thead>
              <tr style="background:#f8fafc;text-align:left;border-bottom:2px solid #cbd5e1;font-size:12px;color:#475569">
                <th style="padding:8px">Estudiante</th>
                <th style="padding:8px">Correo</th>
                <th style="padding:8px">Nivel</th>
                <th style="padding:8px">Antigüedad</th>
                <th style="padding:8px">Seguimiento</th>
                <th style="padding:8px">Acción</th>
              </tr>
            </thead>
            <tbody>${buildRowsHtml(pendingLeads, false)}</tbody>
          </table>

          <h3 style="margin:0 0 10px;font-size:15px;color:#0369a1">3. Tareas de Estudiantes Pendientes (${hwList.length})</h3>
          <table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:24px">
            <thead>
              <tr style="background:#f8fafc;text-align:left;border-bottom:2px solid #cbd5e1;font-size:12px;color:#475569">
                <th style="padding:8px">Estudiante</th>
                <th style="padding:8px">Correo</th>
                <th style="padding:8px">Tarea</th>
                <th style="padding:8px">Días</th>
              </tr>
            </thead>
            <tbody>${hwRowsHtml}</tbody>
          </table>

          <div style="text-align:center;margin-top:16px">
            <a href="${sheetUrl}" style="display:inline-block;background:#0284c7;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:10px;margin:4px">📊 Abrir Base de Datos Google Sheets</a>
            <a href="${SITE_URL}" style="display:inline-block;background:#1f7a5c;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:10px;margin:4px">🌐 Ir a la Página Web</a>
          </div>
        </div>
      </div>
    </div>`;

  MailApp.sendEmail({
    to: recipients[0],
    cc: recipients.slice(1).join(','),
    subject: subject,
    htmlBody: htmlBody,
    name: 'Teacher Kris CRM'
  });
}

function sendTeacherManualFollowUpCopy_(ss, info) {
  const recipients = getRecipientList_(TEACHER_EMAIL, OWNER_COPY_EMAIL);
  const waDigits = String(info.whatsapp || '').replace(/\D/g, '');
  const waBtn = waDigits
    ? '<a href="https://wa.me/' + waDigits + '" style="display:inline-block;background:#15803d;color:#ffffff;text-decoration:none;font-weight:700;padding:10px 18px;border-radius:9px;margin:4px">💬 Escribir por WhatsApp</a>'
    : '';
  const htmlBody = `
    <div style="margin:0;padding:22px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:580px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1f7a5c 100%);padding:20px 24px;color:#ffffff">
          <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Teacher Kris CRM • Copia de Seguimiento</div>
          <h2 style="margin:6px 0 0;font-size:19px">Seguimiento #${info.stage} enviado a ${escapeHtml_(info.studentName)}</h2>
        </div>
        <div style="padding:22px;font-size:14px;line-height:1.6">
          <p style="margin:0 0 12px">Se envió el correo de seguimiento <strong>Etapa #${info.stage}</strong> al cliente que aún no ha reservado/comprado:</p>
          <ul style="margin:0 0 16px;padding-left:18px;color:#334155">
            <li><strong>Estudiante:</strong> ${escapeHtml_(info.studentName)} (${escapeHtml_(info.recordId || 'N/A')})</li>
            <li><strong>Correo:</strong> ${escapeHtml_(info.clientEmail)}</li>
            <li><strong>Nivel CEFR:</strong> ${escapeHtml_(info.cefrLabel)}</li>
            <li><strong>Fecha de envío:</strong> ${escapeHtml_(info.sentAt)}</li>
          </ul>
          <div style="text-align:center">
            ${waBtn}
            <a href="${ss.getUrl()}" style="display:inline-block;background:#0284c7;color:#ffffff;text-decoration:none;font-weight:700;padding:10px 18px;border-radius:9px;margin:4px">📊 Ver en Google Sheets</a>
          </div>
        </div>
      </div>
    </div>`;

  MailApp.sendEmail({
    to: recipients[0],
    cc: recipients.slice(1).join(','),
    subject: '[Seguimiento #' + info.stage + ' Enviado] ' + info.studentName + ' (' + info.cefrLabel + ')',
    htmlBody: htmlBody,
    replyTo: info.clientEmail || TEACHER_EMAIL,
    name: 'Teacher Kris CRM'
  });
}

function ensureSheetSchema_(ss) {
  const testSheet = ss.getSheetByName('Test_Results');
  if (testSheet) {
    if (String(testSheet.getRange(1, 19).getValue() || '').trim() === '') {
      testSheet.getRange(1, 19).setValue('FollowUp_Stage');
    }
    if (String(testSheet.getRange(1, 20).getValue() || '').trim() === '') {
      testSheet.getRange(1, 20).setValue('Last_FollowUp_Date');
    }
  }
  let logSheet = ss.getSheetByName('FollowUp_Log');
  if (!logSheet) {
    logSheet = ss.insertSheet('FollowUp_Log');
    logSheet.appendRow([
      'Timestamp', 'Record_ID', 'Student_Name', 'Client_Email', 'WhatsApp',
      'CEFR_Level', 'FollowUp_Stage', 'Mode', 'Client_Email_Sent', 'Teacher_Notified'
    ]);
    logSheet.getRange(1, 1, 1, 10).setFontWeight('bold');
  }
  let stuSheet = ss.getSheetByName('Student_Users');
  if (!stuSheet) {
    stuSheet = ss.insertSheet('Student_Users');
    stuSheet.appendRow(['Timestamp', 'Username', 'Password', 'Full_Name', 'Level_Program', 'Student_Email', 'Created_By']);
    stuSheet.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  let hwSheet = ss.getSheetByName('Student_Homeworks');
  if (!hwSheet) {
    hwSheet = ss.insertSheet('Student_Homeworks');
    hwSheet.appendRow([
      'Timestamp', 'Homework_ID', 'Student_Username', 'Student_Name', 'Student_Email',
      'Skill', 'Level', 'Title', 'Instructions', 'Docs_URL', 'File_Name',
      'Interactive_JSON', 'Study_JSON', 'Status', 'Student_Score', 'Student_Picks_JSON',
      'Assigned_By', 'Last_FollowUp_Date', 'FollowUp_Count'
    ]);
    hwSheet.getRange(1, 1, 1, 19).setFontWeight('bold');
  }
}

function sendStudentWelcomeEmail_(toEmail, studentName, username, pass, level) {
  const htmlBody = `
    <div style="margin:0;padding:24px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:580px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1d5b79 55%,#1f7a5c 100%);padding:22px 26px;color:#ffffff">
          <div style="font-size:11px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.85">Teacher Kris English • Portal Estudiantil</div>
          <h2 style="margin:6px 0 0;font-size:20px">¡Bienvenido(a), ${escapeHtml_(studentName)}!</h2>
        </div>
        <div style="padding:24px;font-size:14px;line-height:1.6;color:#334155">
          <p>Tu cuenta de estudiante en <strong>Teacher Kris English</strong> ya está activa (${escapeHtml_(level)}). Inicia sesión en el botón <strong>Admin / Portal</strong> de la web para ver y completar tus tareas:</p>
          <div style="background:#f0fdf4;border:1.5px solid #86efac;border-radius:12px;padding:14px 18px;margin:16px 0">
            <div><strong>Usuario:</strong> ${escapeHtml_(username)}</div>
            <div><strong>Contraseña:</strong> ${escapeHtml_(pass)}</div>
          </div>
          <div style="text-align:center;margin-top:18px">
            <a href="${SITE_URL}" style="display:inline-block;background:#1f7a5c;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:10px">Entrar a Mis Tareas →</a>
          </div>
        </div>
      </div>
    </div>`;
  MailApp.sendEmail({
    to: toEmail,
    subject: 'Tu Acceso al Portal de Tareas — Teacher Kris English',
    htmlBody: htmlBody,
    name: 'Teacher Kris English'
  });
}

function sendHomeworkNotificationEmails_(ss, info, mode, timestamp) {
  const recipients = getRecipientList_(TEACHER_EMAIL, OWNER_COPY_EMAIL);
  const studentEmail = String(info.studentEmail || '').trim();
  const studentName = String(info.studentName || info.studentUsername || 'Estudiante');
  const title = String(info.title || 'Tarea de Inglés');
  const skill = String(info.skill || 'English');
  const score = String(info.studentScore || '');

  const isCompleted = mode === 'completed';
  const isReminder = mode === 'reminder';
  const badgeText = isCompleted ? 'Tarea Completada ✓' : (isReminder ? 'Recordatorio de Tarea Pendiente' : 'Nueva Tarea Asignada');
  const headline = isCompleted
    ? (studentName + ' completó: ' + title)
    : (isReminder ? ('Recordatorio: tienes una tarea pendiente — ' + title) : ('Nueva tarea asignada: ' + title));

  const htmlBody = `
    <div style="margin:0;padding:24px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1d5b79 58%,#1f7a5c 100%);padding:22px 26px;color:#ffffff">
          <div style="font-size:11px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.85">Teacher Kris English • ${badgeText}</div>
          <h2 style="margin:6px 0 0;font-size:20px">${escapeHtml_(headline)}</h2>
        </div>
        <div style="padding:24px;font-size:14px;line-height:1.65;color:#334155">
          <ul style="margin:0 0 18px;padding-left:18px">
            <li><strong>Estudiante:</strong> ${escapeHtml_(studentName)}</li>
            <li><strong>Habilidad / Nivel:</strong> ${escapeHtml_(skill)}${info.level ? ' (' + escapeHtml_(info.level) + ')' : ''}</li>
            <li><strong>Tarea:</strong> ${escapeHtml_(title)}</li>
            ${score ? '<li><strong>Resultado / Estado:</strong> ' + escapeHtml_(score) + '</li>' : ''}
            <li><strong>Fecha:</strong> ${escapeHtml_(timestamp)}</li>
          </ul>
          <div style="text-align:center">
            <a href="${SITE_URL}" style="display:inline-block;background:#1f7a5c;color:#ffffff;text-decoration:none;font-weight:700;padding:11px 20px;border-radius:10px;margin:4px">Abrir Portal de Tareas →</a>
            <a href="${ss.getUrl()}" style="display:inline-block;background:#0284c7;color:#ffffff;text-decoration:none;font-weight:700;padding:11px 20px;border-radius:10px;margin:4px">📊 Ver Base de Datos</a>
          </div>
        </div>
      </div>
    </div>`;

  // 1. Send to student if email exists
  if (studentEmail && studentEmail.indexOf('@') > -1) {
    MailApp.sendEmail({
      to: studentEmail,
      subject: '[' + badgeText + '] ' + title + ' — Teacher Kris English',
      htmlBody: htmlBody,
      name: 'Teacher Kris English'
    });
  }

  // 2. Always notify Teacher Kris + Owner copy
  MailApp.sendEmail({
    to: recipients[0],
    cc: recipients.slice(1).join(','),
    subject: '[' + badgeText + '] ' + studentName + ' — ' + title + (score ? ' (' + score + ')' : ''),
    htmlBody: htmlBody,
    replyTo: studentEmail || TEACHER_EMAIL,
    name: 'Teacher Kris CRM'
  });
}

function logFollowUpToSheet_(ss, timestamp, recordId, studentName, clientEmail, whatsapp, cefrLabel, stage, mode, teacherNotified) {
  const logSheet = ss.getSheetByName('FollowUp_Log');
  if (!logSheet) return;
  logSheet.appendRow([
    timestamp,
    recordId || '',
    studentName || '',
    clientEmail || '',
    whatsapp || '',
    cefrLabel || '',
    'Follow-Up #' + stage,
    mode || 'Auto',
    'Sent',
    teacherNotified ? ('Sent (' + TEACHER_EMAIL + ', ' + OWNER_COPY_EMAIL + ')') : 'No'
  ]);
}

function sendFollowUpEmail_(toEmail, studentName, cefrLabel, lang, stage) {
  const es = lang === 'es';
  const waMsg = encodeURIComponent(
    es
      ? 'Hola Teacher Kris, recibí tu mensaje de seguimiento sobre mi nivel ' + cefrLabel + ' y quiero consultar sobre las clases.'
      : 'Hello Teacher Kris! I received your follow-up about my ' + cefrLabel + ' level and would like to ask about classes.'
  );
  const waUrl = 'https://wa.me/' + WHATSAPP_NUMBER + '?text=' + waMsg;

  let subject = '';
  let headline = '';
  let bodyCopy = '';
  let tipBox = '';

  if (stage === 1) {
    subject = es
      ? '¿Cómo vas con tu meta de inglés, ' + studentName + '? — Teacher Kris'
      : 'Ready for your next English step, ' + studentName + '? — Teacher Kris';
    headline = es ? 'Tu plan personalizado te espera' : 'Your personalized study path is ready';
    bodyCopy = es
      ? 'Hace unos días completaste nuestro test diagnóstico con nivel <strong>' + escapeHtml_(cefrLabel) + '</strong>. Sabemos que elegir un curso o tutoría toma un momento, así que aquí estoy para resolver cualquier duda sin compromiso.'
      : 'A couple of days ago you completed our diagnostic test at level <strong>' + escapeHtml_(cefrLabel) + '</strong>. Choosing the right program takes thought, so I am here to answer any questions with zero pressure.';
    tipBox = es
      ? '<strong>Consejo rápido de Teacher Kris:</strong> Dedicar solo 15 minutos al día a escuchar diálogos claros en inglés acelera tu comprensión auditiva mucho más que memorizar listas largas.'
      : '<strong>Quick Tip from Teacher Kris:</strong> Listening to clear 15-minute daily dialogues boosts fluency much faster than memorizing long vocabulary lists.';
  } else if (stage === 2) {
    subject = es
      ? '¿Aún indeciso con tus clases de inglés? Te ayudamos a elegir — Teacher Kris'
      : 'Still deciding on your English classes? Let us help — Teacher Kris';
    headline = es ? 'Clases 100 % a tu ritmo y horario' : '100% Flexible Pace & Schedule';
    bodyCopy = es
      ? 'Muchos estudiantes dudan antes de empezar por falta de tiempo o miedo a hablar. En <strong>Teacher Kris English</strong> adaptamos cada clase a tu nivel <strong>' + escapeHtml_(cefrLabel) + '</strong>, ya sea en tutoría 1 a 1, curso estructurado o plan empresarial.'
      : 'Many learners hesitate before starting because of busy schedules or speaking nerves. At <strong>Teacher Kris English</strong>, every lesson is tailored to your <strong>' + escapeHtml_(cefrLabel) + '</strong> level—whether 1-on-1 tutoring, structured courses, or corporate training.';
    tipBox = es
      ? '<strong>¿Tienes dudas sobre precios o horarios?</strong> Escríbeme directo por WhatsApp y armamos una opción a tu medida.'
      : '<strong>Questions about schedules or packages?</strong> Message me directly on WhatsApp and we will design the best fit for you.';
  } else {
    subject = es
      ? 'Seguimos aquí cuando decidas dar el paso — Teacher Kris English'
      : 'Here whenever you are ready to start — Teacher Kris English';
    headline = es ? 'Practica gratis mientras decides' : 'Keep practicing for free anytime';
    bodyCopy = es
      ? 'No queremos saturar tu correo; este es nuestro último recordatorio automático. Mientras decides cuándo comenzar tus clases para avanzar desde <strong>' + escapeHtml_(cefrLabel) + '</strong>, puedes usar gratis nuestro Centro de Práctica Interactiva en la web.'
      : 'We respect your inbox—this is our final automatic check-in. Whenever you feel ready to grow beyond <strong>' + escapeHtml_(cefrLabel) + '</strong>, you can always enjoy our free Interactive Practice Hub on the website.';
    tipBox = es
      ? '<strong>Puertas abiertas:</strong> Puedes agendar tu primera sesión o escribirnos por WhatsApp en cualquier momento.'
      : '<strong>Always welcome:</strong> Book your first session or reach out on WhatsApp whenever the timing feels right.';
  }

  const htmlBody = `
    <div style="margin:0;padding:26px;background:#f4f7f9;font-family:Arial,Helvetica,sans-serif;color:#142131">
      <div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:18px;overflow:hidden;border:1px solid #e2e8f0">
        <div style="background:linear-gradient(135deg,#18283b 0%,#1d5b79 58%,#1f7a5c 100%);padding:26px 28px;color:#ffffff">
          <div style="font-size:12px;letter-spacing:1.2px;text-transform:uppercase;opacity:0.85">Teacher Kris English • Follow-Up</div>
          <h2 style="margin:6px 0 0;font-size:22px">${headline}</h2>
        </div>
        <div style="padding:28px;font-size:14.5px;line-height:1.65;color:#334155">
          <p style="margin:0 0 14px">${es ? '¡Hola, ' + escapeHtml_(studentName) + '!' : 'Hello ' + escapeHtml_(studentName) + '!'}</p>
          <p style="margin:0 0 18px">${bodyCopy}</p>
          <div style="background:#f0f9ff;border-left:4px solid #0284c7;border-radius:0 12px 12px 0;padding:14px 16px;margin-bottom:22px;color:#0f172a">
            ${tipBox}
          </div>
          <div style="text-align:center;margin:24px 0 14px">
            <a href="${SITE_URL}" style="display:inline-block;background:#1f7a5c;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:11px;margin:4px">${es ? 'Ver Agenda y Practicar →' : 'View Agenda & Practice →'}</a>
            <a href="${waUrl}" style="display:inline-block;background:#18283b;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:11px;margin:4px">WhatsApp ${WHATSAPP_DISPLAY}</a>
          </div>
          <p style="margin:18px 0 0;font-size:12px;color:#64748b;text-align:center">
            Teacher Kris English • ${TEACHER_EMAIL} • ${WHATSAPP_DISPLAY}
          </p>
        </div>
      </div>
    </div>`;

  MailApp.sendEmail({
    to: toEmail,
    subject: subject,
    htmlBody: htmlBody,
    name: 'Teacher Kris English'
  });
}

/* =========================================================================
   HELPERS
   ========================================================================= */
function getRecipientList_(customTeacher, customOwner) {
  const list = [];
  [customTeacher || TEACHER_EMAIL, customOwner || OWNER_COPY_EMAIL].forEach(addr => {
    const clean = String(addr || '').trim().toLowerCase();
    if (clean && clean.indexOf('@') > -1 && list.indexOf(clean) === -1) list.push(clean);
  });
  return list.length ? list : [TEACHER_EMAIL];
}

function getBookedEmailsSet_(ss) {
  const set = {};
  const bSheet = ss.getSheetByName('Bookings_Agenda');
  if (!bSheet) return set;
  const rows = bSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const em = String(rows[i][3] || '').trim().toLowerCase();
    if (em) set[em] = true;
  }
  return set;
}

function markLeadConvertedByEmail_(ss, email) {
  const clean = String(email || '').trim().toLowerCase();
  if (!clean) return;
  const sheet = ss.getSheetByName('Test_Results');
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][3] || '').trim().toLowerCase() === clean) {
      sheet.getRange(i + 1, 15).setValue('Booked');
    }
  }
}

function updateFollowUpStageByRecord_(ss, recordId, stage, timestamp) {
  const sheet = ss.getSheetByName('Test_Results');
  if (!sheet || !recordId) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]) === String(recordId)) {
      sheet.getRange(i + 1, 19).setValue(stage);
      sheet.getRange(i + 1, 20).setValue(timestamp);
      sheet.getRange(i + 1, 15).setValue('Follow-Up #' + stage + ' Sent');
      break;
    }
  }
}

function maskEmail_(email) {
  const parts = email.split('@');
  if (parts.length !== 2) return email;
  const u = parts[0];
  return (u.length <= 2 ? u[0] + '*' : u.slice(0, 2) + '***') + '@' + parts[1];
}

function escapeHtml_(str) {
  return String(str || '').replace(/[&<>"']/g, function (m) {
    return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[m];
  });
}

function readTabAsObjects(sheet) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    return obj;
  });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
