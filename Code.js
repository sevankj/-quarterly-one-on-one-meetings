const yourEmail = Session.getActiveUser().getEmail();

// Update with your team
const users = [
  // 'user1@example.com',
  // 'user2@example.com'
];

// Days to skip: Sun (0), Mon (1), Thu (4), Fri (5), Sat (6)
const skipDays = [0, 1, 4, 5, 6];

// Static holiday list (from PDF)
const holidayDates2025 = [
  '2025-01-01',
  '2025-01-14',
  '2025-01-26',
  '2025-04-14',
  '2025-05-01',
  '2025-06-07',
  '2025-08-15',
  '2025-08-27',
  '2025-10-02',
  '2025-10-20',
  '2025-10-21',
  '2025-12-25'
];

function scheduleQuarterlyOneOnOnesForUsers() {
  const now = new Date();
  const quarterStart = getQuarterStart(now);
  const quarterEnd = new Date(quarterStart);
  quarterEnd.setMonth(quarterEnd.getMonth() + 3);

  users.forEach(userEmail => {
    let date = new Date(quarterStart);

    while (date < quarterEnd) {
      if (date < now) {
        date.setDate(date.getDate() + 1);
        continue;
      }

      const day = date.getDay();
      if (!skipDays.includes(day) && !isHoliday(date)) {
        const slots = getValidTimeSlots(date);

        for (const start of slots) {
          const end = new Date(start.getTime() + 30 * 60 * 1000);

          const yourBusy = CalendarApp.getDefaultCalendar().getEvents(start, end).length > 0;
          let userBusy = false;

          try {
            const userCal = CalendarApp.getCalendarById(userEmail);
            if (userCal) {
              userBusy = userCal.getEvents(start, end).length > 0;
            }
          } catch (e) {
            Logger.log(`User calendar inaccessible: ${userEmail}`);
          }

          if (!yourBusy && !userBusy) {
            const quarterLabel = getQuarterLabel(start);
            const title = `1:1 (${quarterLabel}) with ${userEmail.split('@')[0]}`;
            const doc = DocumentApp.create(`${title} - ${start.toDateString()}`);
            doc.getBody().appendParagraph(`Meeting Minutes for ${title}\n\n[Add notes here]`);
            const docUrl = doc.getUrl();

            const event = CalendarApp.getDefaultCalendar().createEvent(title, start, end, {
              guests: userEmail,
              sendInvites: true,
              description: `Meeting Minutes: ${docUrl}`
            });

            const props = PropertiesService.getScriptProperties();
            props.setProperty(event.getId(), JSON.stringify({
              docUrl,
              userEmail,
              yourEmail
            }));

            Logger.log(`Scheduled 1:1 with ${userEmail} on ${start}`);
            return; // Schedule only once per user per quarter
          }
        }
      }

      date.setDate(date.getDate() + 1);
    }
  });
}

// ⏱ Only allows 11–1 and 2–4 time blocks
function getValidTimeSlots(date) {
  const slots = [];
  const ranges = [
    [11, 13], // 11am–1pm
    [14, 16]  // 2pm–4pm
  ];

  ranges.forEach(([startHour, endHour]) => {
    for (let hour = startHour; hour < endHour; hour++) {
      const start = new Date(date);
      start.setHours(hour, 0, 0, 0);
      if (start > new Date()) slots.push(start);
    }
  });

  return slots;
}

function isHoliday(date) {
  const yyyyMMdd = date.toISOString().split('T')[0];
  return holidayDates2025.includes(yyyyMMdd);
}

function getQuarterStart(date) {
  const month = date.getMonth();
  const quarter = Math.floor(month / 3);
  return new Date(date.getFullYear(), quarter * 3, 1);
}

function getQuarterLabel(date) {
  const month = date.getMonth();
  const quarter = Math.floor(month / 3) + 1;
  return `Q${quarter} ${date.getFullYear()}`;
}

function setupMinutesEmailTrigger() {
  ScriptApp.newTrigger("sendSummaryEmails")
    .timeBased()
    .everyHours(1)
    .create();
}

function sendSummaryEmails() {
  const calendar = CalendarApp.getDefaultCalendar();
  const now = new Date();
  const oneHourAgo = new Date(now.getTime() - 60 * 60 * 1000);
  const props = PropertiesService.getScriptProperties();
  const keys = props.getKeys();

  keys.forEach(eventId => {
    const details = JSON.parse(props.getProperty(eventId));
    const event = calendar.getEventById(eventId);

    if (event && event.getEndTime() < now && event.getEndTime() > oneHourAgo) {
      const quarterLabel = getQuarterLabel(event.getStartTime());

      const emailBody = `
Hi,

This was your scheduled 1:1 meeting for **${quarterLabel}**.

📄 Meeting Minutes: ${details.docUrl}

Please update and finalize the notes if not done already.

Thanks,  
Automated Scheduler`;

      MailApp.sendEmail(details.yourEmail, "1:1 Meeting Summary", emailBody);
      MailApp.sendEmail(details.userEmail, "1:1 Meeting Summary", emailBody);

      props.deleteProperty(eventId); // Clean up
    }
  });
}