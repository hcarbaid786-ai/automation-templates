/**
 * Salon / Clinic Booking Autopilot (Google Apps Script)
 * Form responses sheet columns (in order):
 * Timestamp | Name | Phone | Email | Service | Date | Time
 * The script adds: Status | Reminder sent | Review sent
 */

const CONFIG = {
  businessName: 'Your Salon',
  staffEmail: 'owner@example.com',
  reviewLink: 'https://g.page/r/YOUR_REVIEW_LINK',
  timezone: 'Asia/Karachi',
  reminderHour: 9,
};

const COL = { name: 2, phone: 3, email: 4, service: 5, date: 6, time: 7, status: 8, reminder: 9, review: 10 };

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  sheet.getRange(1, COL.status, 1, 3).setValues([['Status', 'Reminder sent', 'Review sent']]);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onBooking').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(CONFIG.reminderHour).inTimezone(CONFIG.timezone).create();
}

function onBooking(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const b = readRow_(sheet, row);
  sheet.getRange(row, COL.status).setValue('Confirmed');

  if (b.email) {
    MailApp.sendEmail(b.email, `Your booking at ${CONFIG.businessName} is confirmed`,
      `Hi ${b.name},\n\nYour ${b.service} is booked for ${b.dateText} at ${b.timeText}.\n` +
      `Need to change it? Just reply to this email.\n\nSee you soon,\n${CONFIG.businessName}`);
  }
  MailApp.sendEmail(CONFIG.staffEmail, `New booking: ${b.name}, ${b.dateText} ${b.timeText}`,
    `${b.name} (${b.phone}) booked ${b.service} on ${b.dateText} at ${b.timeText}.`);
}

function dailyRun() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const last = sheet.getLastRow();
  if (last < 2) return;

  const today = dayKey_(new Date());
  const tomorrow = dayKey_(new Date(Date.now() + 86400000));
  const yesterday = dayKey_(new Date(Date.now() - 86400000));

  for (let row = 2; row <= last; row++) {
    const b = readRow_(sheet, row);
    if (!b.email || b.status === 'Cancelled' || !b.date) continue;
    const day = dayKey_(b.date);

    if (day === tomorrow && !b.reminderSent) {
      MailApp.sendEmail(b.email, `Reminder: your appointment tomorrow at ${CONFIG.businessName}`,
        `Hi ${b.name},\n\nA quick reminder: your ${b.service} is tomorrow (${b.dateText}) at ${b.timeText}.\n` +
        `If you can't make it, please reply so we can offer the slot to someone else.\n\n${CONFIG.businessName}`);
      sheet.getRange(row, COL.reminder).setValue(today);
    }

    if (day === yesterday && !b.reviewSent) {
      MailApp.sendEmail(b.email, `Thank you for visiting ${CONFIG.businessName}`,
        `Hi ${b.name},\n\nThank you for coming in yesterday. If you enjoyed your ${b.service}, ` +
        `a quick review would mean a lot to us:\n${CONFIG.reviewLink}\n\n${CONFIG.businessName}`);
      sheet.getRange(row, COL.review).setValue(today);
    }
  }
}

function readRow_(sheet, row) {
  const v = sheet.getRange(row, 1, 1, COL.review).getValues()[0];
  const date = v[COL.date - 1] instanceof Date ? v[COL.date - 1] : null;
  const time = v[COL.time - 1];
  return {
    name: v[COL.name - 1],
    phone: v[COL.phone - 1],
    email: v[COL.email - 1],
    service: v[COL.service - 1],
    date: date,
    dateText: date ? Utilities.formatDate(date, CONFIG.timezone, 'EEE d MMM') : '',
    timeText: time instanceof Date ? Utilities.formatDate(time, CONFIG.timezone, 'h:mm a') : String(time),
    status: v[COL.status - 1],
    reminderSent: v[COL.reminder - 1],
    reviewSent: v[COL.review - 1],
  };
}

function dayKey_(d) {
  return Utilities.formatDate(d, CONFIG.timezone, 'yyyy-MM-dd');
}
