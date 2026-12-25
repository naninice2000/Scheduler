const CALENDAR_ID = 'primary';
const TIMEZONE = 'America/Los_Angeles'; // Source of truth for availability & calendar creation
const HOST_NAME = 'Venkata Duggirala';

// Availability rules by day of week (0 = Sunday, 1 = Monday, ..., 6 = Saturday)
// Times are in minutes from midnight.
// lastStart is the latest allowed START time for BOTH 30-min and 1-hr slots.
const SCHEDULE_RULES = {
  0: [
    { start: 10 * 60, lastStart: 12 * 60 },          // Sunday AM: 10:00 AM - 12:30 PM (last start 12:00 PM)
    { start: 13 * 60 + 30, lastStart: 18 * 60 + 30 } // Sunday PM: last start 6:30 PM PT
  ],
  1: [ { start: 15 * 60, lastStart: 17 * 60 } ],     // Monday: 3:00 PM - 5:30 PM (last start 5:00 PM)
  2: [ { start: 15 * 60, lastStart: 17 * 60 } ],     // Tuesday: 3:00 PM - 5:30 PM (last start 5:00 PM)
  3: [],                                            // Wednesday: Blocked
  4: [ { start: 15 * 60, lastStart: 17 * 60 } ],     // Thursday: 3:00 PM - 5:30 PM (last start 5:00 PM)
  5: [ { start: 15 * 60, lastStart: 17 * 60 } ],     // Friday: 3:00 PM - 5:30 PM (last start 5:00 PM)
  6: [ { start: 13 * 60 + 30, lastStart: 18 * 60 + 30 } ] // Saturday: last start 6:30 PM PT
};

function doGet(e) {
  const dateStr = e && e.parameter ? e.parameter.date : '';
  const duration = parseInt((e && e.parameter && e.parameter.duration) || '30', 10);

  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || ![30, 60].includes(duration)) {
    return jsonResponse({ error: 'Invalid date or duration parameter.' });
  }

  try {
    const slots = getAvailableSlots(dateStr, duration);
    return jsonResponse({ date: dateStr, duration: duration, slots: slots });
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const { startIso, duration, guestTimeZone, guestName, guestEmail, notes } = data;

    if (!startIso || !guestName || !guestEmail || ![30, 60].includes(Number(duration))) {
      return jsonResponse({ success: false, error: 'Missing required booking fields.' });
    }

    const startTime = new Date(startIso);
    if (isNaN(startTime.getTime())) {
      return jsonResponse({ success: false, error: 'Invalid startIso timestamp.' });
    }

    const endTime = new Date(startTime.getTime() + Number(duration) * 60000);

    // Double-check calendar conflict before booking (prevents race conditions)
    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    const existingEvents = calendar.getEvents(startTime, endTime)
      .filter(ev => ev.getTransparency() !== CalendarApp.EventTransparency.TRANSPARENT);

    if (existingEvents.length > 0) {
      return jsonResponse({ success: false, error: 'This slot was just booked. Please pick another time.' });
    }

    const descriptionLines = [
      notes ? `Notes from guest:\n${notes}` : 'Scheduled via booking page.',
      guestTimeZone ? `Guest timezone: ${guestTimeZone}` : ''
    ].filter(Boolean);

    // Create event via Advanced Calendar Service to generate Google Meet link & send invites
    const eventResource = {
      summary: `${duration}-Min Meeting: ${guestName} & ${HOST_NAME}`,
      description: descriptionLines.join('\n\n'),
      start: { dateTime: startTime.toISOString(), timeZone: TIMEZONE },
      end: { dateTime: endTime.toISOString(), timeZone: TIMEZONE },
      attendees: [
        { email: guestEmail, displayName: guestName }
      ],
      conferenceData: {
        createRequest: {
          requestId: Utilities.getUuid(),
          conferenceSolutionKey: { type: 'hangoutsMeet' }
        }
      },
      reminders: { useDefault: true }
    };

    const createdEvent = Calendar.Events.insert(eventResource, CALENDAR_ID, {
      conferenceDataVersion: 1,
      sendUpdates: 'all'
    });

    return jsonResponse({
      success: true,
      eventId: createdEvent.id,
      meetLink: createdEvent.hangoutLink || ''
    });

  } catch (err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

function getAvailableSlots(dateStr, durationMins) {
  const [year, month, day] = dateStr.split('-').map(Number);
  // Probe at UTC noon so day-of-week is unambiguous across local midnight shifts
  const probeDate = new Date(Date.UTC(year, month - 1, day, 12, 0, 0));
  const dayOfWeek = Number(Utilities.formatDate(probeDate, TIMEZONE, 'u')) % 7; // 0=Sun..6=Sat

  const windows = SCHEDULE_RULES[dayOfWeek] || [];
  if (windows.length === 0) return [];

  const baseOffset = getTzOffset(probeDate);
  const dayStart = new Date(`${dateStr}T00:00:00${baseOffset}`);
  const dayEnd = new Date(`${dateStr}T23:59:59${baseOffset}`);

  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
  const busyEvents = calendar.getEvents(dayStart, dayEnd)
    .filter(ev => ev.getTransparency() !== CalendarApp.EventTransparency.TRANSPARENT)
    .map(ev => ({
      start: ev.getStartTime().getTime(),
      end: ev.getEndTime().getTime()
    }));

  const nowMs = Date.now();
  const minNoticeMs = nowMs + 60 * 60 * 1000; // 1-hour minimum booking notice
  const slots = [];

  windows.forEach(win => {
    for (let m = win.start; m <= win.lastStart; m += 30) {
      const hh = String(Math.floor(m / 60)).padStart(2, '0');
      const mm = String(m % 60).padStart(2, '0');
      const slotOffset = getTzOffset(new Date(`${dateStr}T${hh}:${mm}:00${baseOffset}`));
      const slotStart = new Date(`${dateStr}T${hh}:${mm}:00${slotOffset}`);
      const slotStartMs = slotStart.getTime();
      const slotEndMs = slotStartMs + durationMins * 60000;

      if (slotStartMs < minNoticeMs) continue;

      const hasConflict = busyEvents.some(busy => slotStartMs < busy.end && slotEndMs > busy.start);
      if (!hasConflict) {
        slots.push({
          startIso: slotStart.toISOString(),
          label: formatTimeLabel(m)
        });
      }
    }
  });

  return slots;
}

function getTzOffset(date) {
  const raw = Utilities.formatDate(date, TIMEZONE, 'Z'); // e.g., -0800 or -0700
  return raw.slice(0, 3) + ':' + raw.slice(3);         // e.g., -08:00 or -07:00
}

function formatTimeLabel(totalMinutes) {
  const h24 = Math.floor(totalMinutes / 60);
  const m = totalMinutes % 60;
  const suffix = h24 >= 12 ? 'PM' : 'AM';
  const h12 = h24 % 12 || 12;
  return `${h12}:${String(m).padStart(2, '0')} ${suffix}`;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}