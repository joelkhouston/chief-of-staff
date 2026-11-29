/**
 * AutoScheduler.js — Multi-User Project-Card Aware Open-Slot Suggester & Calendar Block Writer
 */

function suggestForOpenSlot(dateStr, startTime24, durationMin, slotTitle) {
  const cfg = getUserConfig_();
  const tz = cfg.timezone;
  const tzOffset = Utilities.formatDate(new Date(), tz, 'XXX');

  let targetDate = dateStr;
  let targetStart = startTime24;
  let targetDur = Number(durationMin) || 60;
  let label = slotTitle || 'Open Window';

  if (!targetDate || !targetStart) {
    const upcoming = getAvailableCalendarSlots_(4);
    if (upcoming.length === 0) {
      throw new Error('No open focus windows found in the next 4 days.');
    }
    const first = upcoming[0];
    targetDate = first.date;
    targetStart = first.start_time;
    targetDur = Math.min(first.available_min, 60);
    label = `${first.day_name} ${first.energy_type}`;
  }

  const slotStartDate = new Date(`${targetDate}T${targetStart}:00${tzOffset}`);
  const dayName = Utilities.formatDate(slotStartDate, tz, 'EEEE');
  const cappedDur = Math.min(Math.max(targetDur, 15), 60);

  const cards = typeof getProjectCards === 'function' ? getProjectCards() : [];
  const projectsSummary = typeof formatProjectsContextForPrompt_ === 'function'
    ? formatProjectsContextForPrompt_(cards)
    : 'No project cards found.';

  const history = typeof getCompletionAndScheduleContext_ === 'function'
    ? getCompletionAndScheduleContext_()
    : { doneTasks: [], scheduledTasks: [], calendarEvents: [] };

  const prompt = `Suggest up to 3 ranked, high-leverage tasks for this open calendar window.

OPEN WINDOW DETAILS:
- Window: ${label}
- Day & Date: ${dayName} (${targetDate})
- Start Time: ${targetStart} | Available Duration: ${targetDur} minutes (max block ${cappedDur} min)

LIVE PROJECT CARDS & OPEN CHECKLIST ITEMS:
${projectsSummary}

STRICT EXCLUSION LIST — ALREADY DONE OR ALREADY SCHEDULED (NEVER SUGGEST THESE):
- Completed Tasks: ${history.doneTasks.join('; ') || 'None'}
- Already Scheduled: ${history.scheduledTasks.join('; ') || 'None'}

INSTRUCTIONS:
1. Return up to 3 ranked options drawn from open checklist items across the user's project cards (use the exact project_id and project name for project_tag).
2. NEVER pitch anything that overlaps with Completed Tasks or Already Scheduled blocks.
3. Fit duration_min cleanly inside ${targetDur} minutes.`;

  const schema = {
    type: 'OBJECT',
    properties: {
      window_advice: { type: 'STRING' },
      options: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            rank: { type: 'INTEGER' },
            project_id: { type: 'STRING' },
            project_tag: { type: 'STRING' },
            tier: { type: 'STRING' },
            title: { type: 'STRING' },
            duration_min: { type: 'INTEGER' },
            why_now: { type: 'STRING' },
            two_min_start: { type: 'STRING' },
            stopping_rule: { type: 'STRING' }
          },
          required: ['rank', 'project_id', 'project_tag', 'tier', 'title', 'duration_min', 'why_now', 'two_min_start', 'stopping_rule']
        }
      }
    },
    required: ['window_advice', 'options']
  };

  const res = callGeminiStructured_(
    'gemini-3.8-flash',
    getSystemCharter(),
    prompt,
    schema,
    'open_slot_suggester'
  );

  return {
    dateStr: targetDate,
    dayName: dayName,
    startTime24: targetStart,
    windowLabel: `${dayName} ${targetDate} @ ${Utilities.formatDate(slotStartDate, tz, 'h:mm a')} (${label})`,
    advice: res.window_advice,
    options: (res.options || []).slice(0, 3).map(opt => ({
      ...opt,
      duration_min: Math.min(Math.max(Number(opt.duration_min) || 30, 15), targetDur)
    }))
  };
}

function commitScheduledBlocks(blocks) {
  if (!blocks || blocks.length === 0) {
    throw new Error('No blocks selected to write to Google Calendar.');
  }

  const cfg = getUserConfig_();
  const tz = cfg.timezone;
  const cutoffHour = cfg.cutoffHour;
  const cutoffLabel = formatCutoffLabel_(cutoffHour);
  const tzOffset = Utilities.formatDate(new Date(), tz, 'XXX');

  const ss = getUserSpreadsheet_();
  const queueSheet = ss.getSheetByName('Task_Queue');
  const queueData = queueSheet ? queueSheet.getDataRange().getValues() : [];
  const calendars = getIncludedCalendars_();
  const freeRegex = getFreePeriodRegex_();

  const colorMap = {
    'Tier 1A - Teaching': '9',
    'Tier 1B - Consulting/PD': '10',
    'Tier 2 - AI Policy': '3',
    'Personal / Spanish & Ops': '6',
    'Tier 4 - Sandbox/Icebox': '5',
    'Protected Anchor / Recovery': '2'
  };

  let createdCount = 0;
  const skipped = [];

  blocks.forEach(b => {
    if (b.writeToCalendar === false) return;

    const startDate = new Date(`${b.dateStr}T${b.startTimeStr}:00${tzOffset}`);
    const endDate = new Date(startDate.getTime() + Number(b.durationMin) * 60000);

    const endHour = Number(Utilities.formatDate(endDate, tz, 'H'));
    const endMin = Number(Utilities.formatDate(endDate, tz, 'm'));
    if (endHour > cutoffHour || (endHour === cutoffHour && endMin > 0)) {
      skipped.push(`${b.title} (crosses ${cutoffLabel} cutoff)`);
      return;
    }

    let conflictTitle = null;
    for (const cal of calendars) {
      try {
        const res = Calendar.Events.list(cal.id, {
          timeMin: startDate.toISOString(),
          timeMax: endDate.toISOString(),
          singleEvents: true
        });
        const hit = (res.items || []).find(ev => {
          if (!ev.start || !ev.start.dateTime) return false;
          if (ev.transparency === 'transparent') return false;
          if (freeRegex.test(ev.summary || '')) return false;
          return true;
        });
        if (hit) {
          conflictTitle = hit.summary || 'existing event';
          break;
        }
      } catch (e) {}
    }

    if (conflictTitle) {
      skipped.push(`${b.title} (conflicts with "${conflictTitle}")`);
      return;
    }

    const isFixed = Boolean(b.isFixedEvent || b.isProtectedAnchor);
    const summaryTitle = isFixed ? b.title : `[Focus] ${b.title}`;
    const descLines = [
      b.projectTag ? `Project: ${b.projectTag}` : '',
      `Tier: ${b.tier}`,
      `2-Min Entry Action: ${b.twoMinStart}`,
      `Stopping Rule: ${b.stoppingRule}`
    ].filter(Boolean).join('\n');

    const eventResource = {
      summary: summaryTitle,
      description: descLines,
      start: { dateTime: startDate.toISOString(), timeZone: tz },
      end: { dateTime: endDate.toISOString(), timeZone: tz },
      colorId: colorMap[b.tier] || '9',
      reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 10 }] }
    };

    const createdEvent = Calendar.Events.insert(eventResource, 'primary');
    const formattedSlot = Utilities.formatDate(startDate, tz, 'EEE MMM d, h:mm a');

    if (!isFixed && queueSheet) {
      let updatedExisting = false;
      if (b.existingTaskId) {
        for (let i = 1
