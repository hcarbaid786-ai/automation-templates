# Salon / Clinic Booking Autopilot

Stops lost bookings and no-shows without any new app for staff.

## What it does

1. A customer books through a Google Form (name, phone, email, service, date, time).
2. The booking lands in a Google Sheet with status **Confirmed**.
3. The customer instantly gets a confirmation email.
4. The day before, they get a reminder (cuts no-shows).
5. The day after, they get a thank-you with a link to leave a Google review.
6. Staff get an email alert for every new booking.

## Setup (about 10 minutes)

1. Create a Google Form with these questions, in this order: **Name**, **Phone**, **Email**, **Service**, **Date** (date question), **Time** (time question).
2. In the form, open **Responses → Link to Sheets**.
3. In the sheet, open **Extensions → Apps Script**, paste `Code.gs`, and fill in the `CONFIG` block at the top.
4. Run `setup` once and approve the permissions.

That's it. `setup` installs two triggers: one on every form submission, and one that runs daily at 9 AM for reminders and review requests.

## Customising

- Change the message texts in `CONFIG`.
- Swap email for WhatsApp by sending through a WhatsApp Business API provider (customers must opt in on the form).
- Add a **Status** column value of `Cancelled` to stop reminders for that row.
