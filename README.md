# CSN Certification Exam Registration System

CIT 260 final project by Lars Leonard. One Node.js web app with a login page, a student registration portal, and a faculty portal.

**Live demo:** https://csn-exam-registration.onrender.com (log in with the demo accounts below)

## Screenshots

**Student: registering for an exam**
![Student registration page](screenshots/student-register.png)

**Automated confirmation email**
![Confirmation email](screenshots/email-confirmation.png)

**Faculty: exam sessions**
![Faculty sessions page](screenshots/faculty-sessions.png)

**Faculty: editable email templates**
![Email templates page](screenshots/email-templates.png)
![Email templates page, continued](screenshots/email-templates-2.png)

**Faculty: reports with CSV, Excel and PDF export**
![Reports page](screenshots/reports.png)




**Stack (all free tiers):** GitHub (code) · Supabase PostgreSQL (database) · Render (hosting) · Brevo (email)

## Files

| File | What it is |
| --- | --- |
| `schema.sql` | Creates the 10 tables, triggers and starting data. Run once in Supabase. |
| `server.js` | The whole app: pages, rules, emails, reports. |
| `package.json` | The libraries Render installs. |
| `sample-files/` | Example student and faculty files for the Semester data page. |

## Setup

### 1. Database (Supabase)
1. Open your Supabase project, then **SQL Editor** → **New query**.
2. Open `schema.sql`, copy everything, paste it in, and click **Run**. You should see "Success. No rows returned."
3. Click **Connect** at the top of the project. Under **Session pooler**, copy the connection string (starts with `postgresql://postgres.`).
4. Replace `[YOUR-PASSWORD]` in it with your database password. Keep this string private; it goes into Render in step 3.

### 2. Code (GitHub)
1. On GitHub, click **+** → **New repository**. Name it `exam-registration`, keep it **Public** or Private, and click **Create repository**.
2. Click **uploading an existing file**, drag in `server.js`, `schema.sql`, `package.json`, `README.md` and the `sample-files` folder, then click **Commit changes**.

### 3. Hosting (Render)
1. On Render, click **New** → **Web Service** → pick the `exam-registration` repository.
2. Settings: Language **Node**, Build command `npm install`, Start command `npm start`, Instance type **Free**.
3. Under **Environment Variables**, add:

| Name | Value |
| --- | --- |
| `DATABASE_URL` | The Supabase connection string from step 1 |
| `SESSION_SECRET` | Any long random text (mash the keyboard, 30+ characters) |
| `BREVO_API_KEY` | From Brevo: **SMTP & API** → **API Keys** → **Generate a new API key** |
| `EMAIL_FROM` | The sender email you verified in Brevo |
| `DEMO_EMAIL` | Your own Gmail/Outlook address, so demo students' emails reach you |

4. Click **Deploy Web Service**. When the log says "Exam registration running", open the `.onrender.com` link at the top.

The free Render plan sleeps after 15 minutes of no visitors; the first visit after that takes about a minute to wake up.

## Demo accounts

Created automatically the first time the app starts. Password for all: `Password123`

| Role | NSHE IDs |
| --- | --- |
| Faculty | `1000000001`, `1000000002`, `1000000003` |
| Students | `2000000001` – `2000000005` |

With `DEMO_EMAIL=you@gmail.com`, student 1's emails go to `you+student1@gmail.com`, which lands in your normal inbox.

## Requirements map

| Req | Where it lives |
| --- | --- |
| 1, 15 | Trigger `check_registration`: one non-cancelled registration per exam; cancel then re-register. History table on the student page. |
| 2, 14 | Session dropdown shows campus, date, time, room and seats left; refreshes every 15 seconds. |
| 3, 4, 17 | One login page; NSHE ID must be in STUDENT or FACULTY; routed by role. Files loaded on **Semester data**. |
| 5, 6 | Capacity per session (default 20); trigger blocks overbooking; full sessions are left out of the dropdown. |
| 7 | Cancel button shows until 5 minutes before the start; the server checks the time again. |
| 8, 13 | Create-session form requires exam, campus/building/room, date, times and one proctor; trigger `check_room_overlap` blocks room overlaps. |
| 9, 10, 11 | Emails use the templates on **Email templates**: confirmation, cancellation, 24-hour reminder, session cancelled. Logged in EMAIL_LOG. |
| 12 | Changing a session's room sends no email. |
| 16 | **Reports**: filter by exam, campus, proctor, student, dates; export CSV, Excel or PDF. |
| 18 | **Exams**: add, remove or re-add approved exams. |
| 19 | **Semester data** → wipe: clears students, sessions, registrations and email log. |

## 24-hour reminders

The app checks every 15 minutes while it is awake. Because the free Render plan sleeps, you can add a free scheduled ping: set a `CRON_KEY` environment variable to any random text, then at cron-job.org create a job every 30 minutes for `https://YOUR-APP.onrender.com/cron/reminders?key=YOUR_CRON_KEY`. Faculty can also click **Send due reminders now** on the Semester data page.
