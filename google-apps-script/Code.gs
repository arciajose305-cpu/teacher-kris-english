/**
 * Teacher Kris English — Google Sheets Live Sync & Branded HTML Email Engine
 * Instructor notification email: krisbelle1984@gmail.com
 */
const TEACHER_EMAIL = 'krisbelle1984@gmail.com';
const WHATSAPP_NUMBER = '50760397563';
const WHATSAPP_DISPLAY = '+507 6039-7563';

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getSchedule';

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

  if (action === 'getDashboardData') {
    return jsonResponse({
      ok: true,
      tests: readTabAsObjects(ss.getSheetByName('Test_Results')),
      bookings: readTabAsObjects(ss.getSheetByName('Bookings_Agenda')),
      chats: readTabAsObjects(ss.getSheetByName('FollowUp_CRM_Chats'))
    });
  }

  return jsonResponse({ ok: true, message: 'Teacher Kris Sync API is online.' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

    if (payload.type === 'test_result') {
      const sheet = ss.getSheetByName('Test_Results');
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
        'Sent (' + TEACHER_EMAIL + ')'
      ]);

      // 1. Send themed HTML result email to the client
      if (payload.clientEmail && payload.clientHtmlEmail) {
        const clientSubject = payload.uiLang === 'es'
          ? 'Tu Resultado del Test de Inglés (' + payload.cefrCode + ') — Teacher Kris English'
          : 'Your English Level Test Result (' + payload.cefrCode + ') — Teacher Kris English';
        MailApp.sendEmail({
          to: payload.clientEmail,
          subject: clientSubject,
          htmlBody: payload.clientHtmlEmail,
          name: 'Teacher Kris English'
        });
      }

      // 2. Send full detailed report email to krisbelle1984@gmail.com
      if (payload.teacherHtmlEmail) {
        MailApp.sendEmail({
          to: TEACHER_EMAIL,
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

      // Mark slot as Booked if spots reach 0
      const schedSheet = ss.getSheetByName('Available_Schedule');
      if (schedSheet) {
        const data = schedSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          const dStr = (data[i][0] instanceof Date)
            ? Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'yyyy-MM-dd')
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
        MailApp.sendEmail({
          to: TEACHER_EMAIL,
          subject: '[Nueva Reserva Agenda] ' + payload.studentName + ' — ' + payload.selectedDate + ' ' + payload.selectedTime,
          htmlBody: payload.teacherHtmlEmail,
          replyTo: payload.clientEmail || TEACHER_EMAIL,
          name: 'Teacher Kris Platform'
        });
      }

      return jsonResponse({ ok: true, saved: 'Bookings_Agenda', emailsSent: true });
    }

    if (payload.type === 'chat_log') {
      const sheet = ss.getSheetByName('FollowUp_CRM_Chats');
      sheet.appendRow([
        now,
        (payload.channel || 'AI').toUpperCase(),
        (payload.lang || 'EN').toUpperCase(),
        payload.sender || 'Client',
        payload.message || '',
        'Active Chat',
        'Review in Admin'
      ]);
      return jsonResponse({ ok: true, saved: 'FollowUp_CRM_Chats' });
    }

    if (payload.type === 'followup_update') {
      const sheet = ss.getSheetByName('Test_Results');
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]) === String(payload.recordId)) {
          sheet.getRange(i + 1, 15).setValue(payload.status || 'Contacted');
          sheet.getRange(i + 1, 16).setValue(payload.notes || '');
          break;
        }
      }
      return jsonResponse({ ok: true, updated: true });
    }

    if (payload.type === 'add_schedule_slot') {
      const sheet = ss.getSheetByName('Available_Schedule');
      sheet.appendRow([
        payload.date,
        payload.dayName || '',
        payload.time,
        payload.serviceTypes || 'Courses & Private Tutoring',
        'Available',
        Number(payload.spots || 1),
        payload.notes || 'Added from Admin Panel'
      ]);
      return jsonResponse({ ok: true, saved: 'Available_Schedule' });
    }

    return jsonResponse({ ok: false, error: 'Unknown payload type' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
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
