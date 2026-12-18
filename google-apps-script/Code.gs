/**
 * Teacher Kris English — Google Sheets Live Sync, Email OTP Verification,
 * Dual Branded HTML Reports & Automated Follow-Up Engine for Undecided Leads
 *
 * Setup:
 * 1. Open your Google Sheet -> Extensions -> Apps Script -> paste this file -> Save.
 * 2. Run `setupDailyFollowUpTrigger` once to activate automatic follow-ups for undecided clients.
 * 3. Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 * 4. Copy the Web App URL into Admin -> 4. Google Sheets & Email Sync on the website.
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
      const email = String(payload.clientEmail || '').trim();
      const stage = Number(payload.stage || 1);
      const lang = String(payload.uiLang || 'es').toLowerCase() === 'en' ? 'en' : 'es';
      if (email && email.indexOf('@') > -1) {
        sendFollowUpEmail_(email, payload.studentName || 'Estudiante', payload.cefrLabel || 'A2', lang, stage);
        updateFollowUpStageByRecord_(ss, payload.recordId, stage, now);
      }
      return jsonResponse({ ok: true, followUpSent: true, stage: stage });
    }

    if (payload.type === 'run_followups_now') {
      const count = runAutomatedFollowUps();
      return jsonResponse({ ok: true, sentCount: count });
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
   AUTOMATED FOLLOW-UP DRIP FOR UNDECIDED CLIENTS (DAY 2, DAY 5, DAY 10)
   ========================================================================= */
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
  const testSheet = ss.getSheetByName('Test_Results');
  if (!testSheet) return 0;

  const bookedEmails = getBookedEmailsSet_(ss);
  const data = testSheet.getDataRange().getValues();
  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const nowStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  let sentCount = 0;

  const skipStatuses = ['enrolled', 'booked', 'purchased', 'closed', 'unsubscribed'];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const createdRaw = row[0];
    const studentName = String(row[2] || '').trim();
    const clientEmail = String(row[3] || '').trim().toLowerCase();
    const uiLang = String(row[6] || 'ES').toLowerCase() === 'en' ? 'en' : 'es';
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
    const daysSince = Math.floor((now.getTime() - createdDate.getTime()) / (1000 * 60 * 60 * 24));

    let nextStage = 0;
    if (stage === 0 && daysSince >= 2) nextStage = 1;
    else if (stage === 1 && daysSince >= 5) nextStage = 2;
    else if (stage === 2 && daysSince >= 10) nextStage = 3;

    if (nextStage > 0) {
      sendFollowUpEmail_(clientEmail, studentName || 'Student', cefrLabel, uiLang, nextStage);
      testSheet.getRange(i + 1, 19).setValue(nextStage);
      testSheet.getRange(i + 1, 20).setValue(nowStr);
      if (status === 'new lead') {
        testSheet.getRange(i + 1, 15).setValue('Auto Follow-Up #' + nextStage);
      }
      sentCount++;
    }
  }

  return sentCount;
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
