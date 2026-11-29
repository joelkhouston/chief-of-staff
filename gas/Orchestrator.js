/**
 * Orchestrator.gs — Cross-Device Web App + Desktop Sidebar Orchestrator,
 * Structured Gemini Engine, Calendar Writer & Daily Triggers.
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('ControlCenter')
    .setTitle('Chief of Staff')
    .setFaviconUrl('https://img.icons8.com/fluency/96/compass.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Chief of Staff')
    .addItem('Open Control Center Sidebar', 'showSidebar')
    .addSeparator()
    .addItem('Run Morning Brief Now', 'runMorningDigest')
    .addItem('Run Evening Shutdown Now', 'runEveningShutdown')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('ControlCenter')
    .setTitle('Chief of Staff')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function setupHubTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const schemas = {
    Task_Queue: [
      'Task_ID', 'Created_At', 'Title', 'Tier', 'Status',
      'TMT_Bottleneck', 'Two_Min_Start', 'If_Then_Cue',
      'Next_Step_Park', 'Scheduled_Block', 'Calendar_Event_ID'
    ],
    Parameters: ['Parameter_Key', 'Value', 'Notes'],
    Audit_Log: ['Timestamp', 'Mode', 'Model_ID', 'HTTP_Status', 'Est_Tokens', 'Verdict']
  };

  Object.entries(schemas).forEach(([tabName, headers]) => {
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) sheet = ss.insertSheet(tabName);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  });

  Logger.log('Hub tabs initialized successfully.');
}

function getActiveQueue() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Task_Queue');
  if (!sheet || sheet.getLastRow() < 2) return [];

  const rows = sheet.getDataRange().getValues().slice(1);
  return rows
    .filter(r => ['Queued', 'Parked', 'Scheduled'].includes(String(r[4])))
    .reverse()
    .slice(0, 8)
    .map(r => ({
      taskId: String(r[0]),
      title: String(r[2]),
      tier: String(r[3]),
      status: String(r[4]),
      twoMinStart: String(r[6]),
      scheduledBlock: String(r[9] || '')
    }));
}

function markTaskDone(taskId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Task_Queue');
  if (!sheet || sheet.getLastRow() < 2) return false;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) {
      const taskTitle = String(data[i][2] || '').trim();
      const rawHint = String(data[i][8] || '').trim();
      const projectIdHint = rawHint.startsWith('PRJ_') ? rawHint : '';

      sheet.getRange(i + 1, 5).setValue('Done');

      if (typeof syncCompletedTaskToProjectCard_ === 'function') {
        syncCompletedTaskToProjectCard_(taskTitle, projectIdHint);
      }
      return true;
    }
  }
  return false;
}

function scheduleTaskToCalendar(taskId, dateStr, startTimeStr, durationMin) {
  if (!dateStr || !startTimeStr) {
    throw new Error('Select both a date and start time.');
  }

  const cfg = getUserConfig_();
  const tz = cfg.timezone;
  const cutoffHour = cfg.cutoffHour;
  const cutoffLabel = formatCutoffLabel_(cutoffHour);
  const tzOffset = Utilities.formatDate(new Date(), tz, 'XXX');

  const duration = Number(durationMin) || 45;
  const startDate = new Date(`${dateStr}T${startTimeStr}:00${tzOffset}`);
  const endDate = new Date(startDate.getTime() + duration * 60000);

  const startHour = Number(Utilities.formatDate(startDate, tz, 'H'));
  const endHour = Number(Utilities.formatDate(endDate, tz, 'H'));
  const endMin = Number(Utilities.formatDate(endDate, tz, 'm'));

  if (startHour >= cutoffHour || endHour > cutoffHour || (endHour === cutoffHour && endMin > 0)) {
    throw new Error(`Blocked by Charter: Focus blocks cannot run at or past your ${cutoffLabel} hard work cutoff.`);
  }

  const calendars = typeof getIncludedCalendars_ === 'function'
    ? getIncludedCalendars_()
    : [{ id: 'primary' }];
  const freeRegex = typeof getFreePeriodRegex_ === 'function'
    ? getFreePeriodRegex_()
    : /\bplan\b/i;

  for (const cal of calendars) {
    try {
      const existing = Calendar.Events.list(cal.id, {
        timeMin: startDate.toISOString(),
        timeMax: endDate.toISOString(),
        singleEvents: true
      });
      const hit = (existing.items || []).find(ev => {
        if (!ev.start || !ev.start.dateTime) return false;
        if (ev.transparency === 'transparent') return false;
        if (freeRegex.test(ev.summary || '')) return false;
        return true;
      });
      if (hit) {
        const busyTitle = hit.summary || 'an existing event';
        throw new Error(`Conflict detected with "${busyTitle}". Pick an open window.`);
      }
    } catch (e) {
      if (e.message && e.message.startsWith('Conflict detected')) throw e;
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queueSheet = ss.getSheetByName('Task_Queue');
  const data = queueSheet.getDataRange().getValues();
  let rowIndex = -1;
  let taskRow = null;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) {
      rowIndex = i + 1;
      taskRow = data[i];
      break;
    }
  }

  if (!taskRow) throw new Error('Task not found in Task_Queue.');

  const [, , title, tier, , , twoMinStart, ifThenCue] = taskRow;
  const colorMap = {
    'Tier 1A - Teaching': '9',
    'Tier 1B - Consulting/PD': '10',
    'Tier 2 - AI Policy': '3',
    'Personal / Spanish & Ops': '6',
    'Tier 4 - Sandbox/Icebox': '5'
  };

  const eventResource = {
    summary: `[Focus] ${title}`,
    description: `Tier: ${tier}\n2-Min Entry Action: ${twoMinStart}\n${ifThenCue ? 'Trigger: ' + ifThenCue : ''}`,
    start: { dateTime: startDate.toISOString(), timeZone: tz },
    end: { dateTime: endDate.toISOString(), timeZone: tz },
    colorId: colorMap[tier] || '9',
    reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 5 }] }
  };

  const created = Calendar.Events.insert(eventResource, 'primary');
  const formattedSlot = Utilities.formatDate(startDate, tz, 'EEE MMM d, h:mm a');

  queueSheet.getRange(rowIndex, 5).setValue('Scheduled');
  queueSheet.getRange(rowIndex, 10).setValue(formattedSlot);
  queueSheet.getRange(rowIndex, 11).setValue(created.id);

  return `Scheduled "${title}" for ${formattedSlot} (${duration} min).`;
}

function runMorningDigest() {
  const active = getActiveQueue();
  if (active.length === 0) return;

  const cutoffLabel = formatCutoffLabel_(getUserConfig_().cutoffHour);
  const summaryList = active.map(t =>
    `- [${t.tier}] ${t.title} (${t.status}${t.scheduledBlock ? ' @ ' + t.scheduledBlock : ''}) -> 2-Min Start: ${t.twoMinStart}`
  ).join('\n');

  const prompt = `Generate a crisp, low-friction Morning Activation Brief (under 150 words) based on the active queue below. Highlight the top 3 priorities and remind the user of their ${cutoffLabel} hard cutoff.\n\nQUEUE:\n${summaryList}`;

  const schema = {
    type: 'OBJECT',
    properties: {
      subject: { type: 'STRING' },
      body: { type: 'STRING' }
    },
    required: ['subject', 'body']
  };

  const brief = callGeminiStructured_('gemini-3.5-flash-lite', getSystemCharter(), prompt, schema, 'morning_brief');
  if (MailApp.getRemainingDailyQuota() > 0) {
    MailApp.sendEmail(Session.getActiveUser().getEmail(), brief.subject, brief.body);
  }
}

function runEveningShutdown() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queueSheet = ss.getSheetByName('Task_Queue');
  if (!queueSheet || queueSheet.getLastRow() < 2) return;

  const range = queueSheet.getDataRange();
  const values = range.getValues();
  let parkedCount = 0;

  for (let i = 1; i < values.length; i++) {
    const status = String(values[i][4]);
    if (status === 'Scheduled' || status === 'In_Progress') {
      values[i][4] = 'Parked';
      if (!values[i][8]) {
        values[i][8] = values[i][6];
      }
      parkedCount++;
    }
  }

  if (parkedCount > 0) {
    range.setValues(values);
  }
  Logger.log(`Evening shutdown complete. Closed ${parkedCount} open loop(s).`);
}

function installDailyTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'runMorningDigest' || fn === 'runEveningShutdown') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('runMorningDigest')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .nearMinute(45)
    .create();

  ScriptApp.newTrigger('runEveningShutdown')
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .nearMinute(45)
    .create();

  Logger.log('Daily triggers installed.');
}

function callGeminiStructured_(modelId, systemInstruction, userPrompt, responseSchema, modeLabel) {
  const apiKey = getGeminiApiKey_();
  const tz = getUserConfig_().timezone;

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${modelId}:generateContent?key=${apiKey}`;
  const payload = {
    systemInstruction: { parts: [{ text: systemInstruction }] },
    contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
    generationConfig: {
      temperature: 0.25,
      responseMimeType: 'application/json',
      responseSchema: responseSchema
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  let response;
  let status = 0;
  for (let attempt = 0; attempt < 3; attempt++) {
    response = UrlFetchApp.fetch(url, options);
    status = response.getResponseCode();
    if (status === 200) break;
    if (status === 429 || status >= 500) {
      Utilities.sleep(Math.pow(2, attempt) * 1500);
      continue;
    }
    break;
  }

  const rawBody = response.getContentText();
  const parsedBody = JSON.parse(rawBody);
  const estTokens = parsedBody.usageMetadata ? parsedBody.usageMetadata.totalTokenCount : 0;

  const auditSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Audit_Log');
  let verdictLog = status === 200 ? 'OK' : 'ERROR';

  if (status !== 200) {
    if (auditSheet) {
      auditSheet.appendRow([
        Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
        modeLabel, modelId, status, estTokens, verdictLog
      ]);
    }
    throw new Error(`Gemini API Error (${status}): ${parsedBody.error ? parsedBody.error.message : rawBody}`);
  }

  const jsonText = parsedBody.candidates[0].content.parts[0].text;
  const structured = JSON.parse(jsonText);
  verdictLog = structured.verdict || 'OK';

  if (auditSheet) {
    auditSheet.appendRow([
      Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
      modeLabel, modelId, status, estTokens, verdictLog
    ]);
  }

  return structured;
}

function getCalendarAgenda(daysAhead) {
  const tz = getUserConfig_().timezone;
  const tzOffset = Utilities.formatDate(new Date(), tz, 'XXX');
  const horizon = Math.min(Math.max(Number(daysAhead) || 3, 1), 7);
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const startWindow = new Date(`${todayStr}T00:00:00${tzOffset}`);
  const endWindow = new Date(startWindow.getTime() + horizon * 86400000);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queueSheet = ss.getSheetByName('Task_Queue');
  const linkedByEventId = {};
  if (queueSheet && queueSheet.getLastRow() > 1) {
    const qRows = queueSheet.getDataRange().getValues().slice(1);
    qRows.forEach(r => {
      const evId = String(r[10] || '').trim();
      if (evId) {
        linkedByEventId[evId] = {
          taskId: String(r[0]),
          status: String(r[4])
        };
      }
    });
  }

  const calendars = typeof getIncludedCalendars_ === 'function'
    ? getIncludedCalendars_()
    : [{ id: 'primary', summary: 'Primary', primary: true }];

  const freeRegex = typeof getFreePeriodRegex_ === 'function'
    ? getFreePeriodRegex_()
    : /\bplan\b/i;

  const events = [];

  calendars.forEach(cal => {
    try {
      const res = Calendar.Events.list(cal.id, {
        timeMin: startWindow.toISOString(),
        timeMax: endWindow.toISOString(),
        singleEvents: true,
        orderBy: 'startTime'
      });

      (res.items || []).forEach(ev => {
        const title = String(ev.summary || '(Untitled Event)');
        const isAllDay = Boolean(ev.start && ev.start.date && !ev.start.dateTime);

        let startDate, endDate, dateStr, dayLabel, timeLabel, startTime24, durationMin;

        if (isAllDay) {
          dateStr = ev.start.date;
          startDate = new Date(`${dateStr}T00:00:00${tzOffset}`);
          endDate = new Date(`${dateStr}T23:59:59${tzOffset}`);
          dayLabel = Utilities.formatDate(startDate, tz, 'EEE, MMM d');
          timeLabel = 'All Day';
          startTime24 = '09:00';
          durationMin = 45;
        } else {
          startDate = new Date(ev.start.dateTime);
          endDate = new Date(ev.end.dateTime);
          dateStr = Utilities.formatDate(startDate, tz, 'yyyy-MM-dd');
          dayLabel = Utilities.formatDate(startDate, tz, 'EEE, MMM d');
          const sFmt = Utilities.formatDate(startDate, tz, 'h:mm a');
          const eFmt = Utilities.formatDate(endDate, tz, 'h:mm a');
          timeLabel = `${sFmt} – ${eFmt}`;
          startTime24 = Utilities.formatDate(startDate, tz, 'HH:mm');
          durationMin = Math.max(Math.round((endDate.getTime() - startDate.getTime()) / 60000), 15);
        }

        const isPlanPeriod = freeRegex.test(title);
        const isFocusBlock = title.startsWith('[Focus]') || title.startsWith('[Protected]');
        const linked = linkedByEventId[ev.id] || null;

        events.push({
          eventId: String(ev.id),
          title: title,
          calendarName: cal.primary ? 'Personal' : String(cal.summary || 'Secondary'),
          dateStr: dateStr,
          dayLabel: dayLabel,
          timeLabel: timeLabel,
          startTime24: startTime24,
          durationMin: durationMin,
          isAllDay: isAllDay,
          isPast: !isAllDay && endDate.getTime() < now.getTime(),
          isPlanPeriod: isPlanPeriod,
          isFocusBlock: isFocusBlock,
          isTracked: Boolean(linked),
          linkedStatus: linked ? linked.status : '',
          sortMs: startDate.getTime()
        });
      });
    } catch (e) {}
  });

  events.sort((a, b) => a.sortMs - b.sortMs);
  return events.slice(0, 30);
}
