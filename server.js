// CSN Certification Exam Registration System
// One Node.js/Express app: login, student portal, faculty portal.
// Data lives in PostgreSQL (Supabase). Emails go out through Brevo.

const express = require('express');
const cookieSession = require('cookie-session');
const bcrypt = require('bcryptjs');
const { Pool, types } = require('pg');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');

types.setTypeParser(1082, (v) => v); // keep DATE columns as 'YYYY-MM-DD' strings

const PORT = process.env.PORT || 3000;
const TZ = 'America/Los_Angeles';
const DATABASE_URL = process.env.DATABASE_URL;
if (!DATABASE_URL) {
  console.error('DATABASE_URL is not set. See README.md.');
  process.exit(1);
}
const isLocalDb = /localhost|127\.0\.0\.1/.test(DATABASE_URL);
const pool = new Pool({
  connectionString: DATABASE_URL,
  ssl: isLocalDb ? false : { rejectUnauthorized: false },
  max: 5,
});

const app = express();
app.set('trust proxy', 1);
app.use(express.urlencoded({ extended: false, limit: '5mb' }));
app.use(cookieSession({
  name: 'examreg',
  secret: process.env.SESSION_SECRET || 'change-me-in-render',
  maxAge: 8 * 60 * 60 * 1000,
  sameSite: 'lax',
  httpOnly: true,
}));

// ---------------------------------------------------------------- helpers
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const q = (text, params) => pool.query(text, params);

function back(res, path, { ok, err } = {}) {
  const p = new URLSearchParams();
  if (ok) p.set('ok', ok);
  if (err) p.set('err', err);
  const s = p.toString();
  res.redirect(path + (s ? (path.includes('?') ? '&' : '?') + s : ''));
}

// Turn a Postgres error into a message a person can read.
function dbMessage(e) {
  if (e && e.code === 'P0001') return e.message;            // RAISE EXCEPTION from our triggers
  if (e && e.code === '23505') return 'That entry already exists.';
  if (e && e.code === '23514') return 'One of the values is not allowed (check the times and numbers).';
  if (e && e.code === '23503') return 'That item is still in use, so it can\'t be removed.';
  console.error(e);
  return 'Something went wrong. Please try again.';
}

const STYLE = `
:root{--blue:#003a70;--blue2:#0b5394;--gold:#f2a900;--bg:#f4f6f9;--card:#fff;--text:#1d2733;--muted:#5d6b7a;--line:#d9dee5;--ok:#1e7d3a;--okbg:#e7f5ec;--err:#a12622;--errbg:#fbeaea}
*{box-sizing:border-box}
body{margin:0;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--text);line-height:1.45}
header{background:var(--blue);color:#fff;border-bottom:4px solid var(--gold)}
.bar{max-width:1100px;margin:0 auto;padding:12px 16px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
.brand{font-weight:700;font-size:18px;margin-right:auto}
.brand small{display:block;font-weight:400;font-size:12px;opacity:.85}
nav a{color:#fff;text-decoration:none;padding:6px 10px;border-radius:6px;font-size:14px}
nav a.on,nav a:hover{background:rgba(255,255,255,.15)}
.who{font-size:13px;opacity:.9}
.who a{color:var(--gold)}
main{max-width:1100px;margin:0 auto;padding:20px 16px 60px}
h1{font-size:24px;margin:4px 0 16px;color:var(--blue)}
h2{font-size:18px;margin:0 0 12px;color:var(--blue)}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px;margin-bottom:18px}
.grid{display:grid;gap:12px;grid-template-columns:repeat(auto-fit,minmax(180px,1fr))}
label{display:block;font-size:13px;font-weight:600;color:var(--muted);margin-bottom:4px}
input,select,textarea{width:100%;padding:9px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff}
textarea{min-height:180px;font-family:ui-monospace,Consolas,monospace;font-size:13px}
button,.btn{display:inline-block;background:var(--blue2);color:#fff;border:0;border-radius:6px;padding:9px 16px;font:inherit;font-weight:600;cursor:pointer;text-decoration:none}
button:hover,.btn:hover{background:var(--blue)}
button.sec,.btn.sec{background:#fff;color:var(--blue2);border:1px solid var(--blue2)}
button.danger{background:var(--err)}
button:disabled{background:#9aa6b2;cursor:not-allowed}
table{width:100%;border-collapse:collapse;font-size:14px}
th,td{text-align:left;padding:8px;border-bottom:1px solid var(--line);vertical-align:top}
th{font-size:12px;text-transform:uppercase;letter-spacing:.03em;color:var(--muted)}
.tablewrap{overflow-x:auto}
.msg{padding:10px 14px;border-radius:8px;margin-bottom:16px;font-weight:500}
.msg.ok{background:var(--okbg);color:var(--ok)}
.msg.err{background:var(--errbg);color:var(--err)}
.tag{display:inline-block;font-size:12px;padding:2px 8px;border-radius:999px;background:#e8eef6;color:var(--blue2);font-weight:600}
.tag.grey{background:#eceff2;color:var(--muted)}.tag.red{background:var(--errbg);color:var(--err)}.tag.green{background:var(--okbg);color:var(--ok)}
.muted{color:var(--muted);font-size:13px}
.row{display:flex;gap:10px;align-items:end;flex-wrap:wrap}
.row>*{flex:1;min-width:160px}
.row>button,.row>.btn{flex:0 0 auto}
.login{max-width:400px;margin:40px auto}
form.inline{display:inline}
code{background:#eef1f5;padding:1px 5px;border-radius:4px}
`;

function page(req, title, body, active = '') {
  const u = req.session && req.session.user;
  const flash = (req.query.ok ? `<div class="msg ok">${esc(req.query.ok)}</div>` : '') +
                (req.query.err ? `<div class="msg err">${esc(req.query.err)}</div>` : '');
  let nav = '';
  if (u && u.role === 'faculty') {
    const items = [['sessions', '/faculty', 'Sessions'], ['exams', '/faculty/exams', 'Exams'],
      ['templates', '/faculty/templates', 'Email templates'], ['reports', '/faculty/reports', 'Reports'],
      ['data', '/faculty/data', 'Semester data']];
    nav = '<nav>' + items.map(([k, h, t]) => `<a href="${h}" class="${k === active ? 'on' : ''}">${t}</a>`).join('') + '</nav>';
  } else if (u && u.role === 'student') {
    nav = '<nav><a href="/student" class="on">Register</a></nav>';
  }
  const who = u ? `<div class="who">${esc(u.name)} · <a href="/logout">Log out</a></div>` : '';
  return `<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)} · CSN Exam Registration</title><style>${STYLE}</style></head>
<body><header><div class="bar"><div class="brand">CSN Certification Exam Registration<small>CIT Department</small></div>${nav}${who}</div></header>
<main>${flash}${body}</main></body></html>`;
}

function requireRole(role) {
  return (req, res, next) => {
    const u = req.session && req.session.user;
    if (!u) return res.redirect('/');
    if (u.role !== role) return res.redirect(u.role === 'faculty' ? '/faculty' : '/student');
    next();
  };
}

const wrap = (fn) => (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);

// Shared query for exam sessions with campus/building/room, proctor and seat counts.
const SESSION_SQL = `
SELECT es.session_id, es.exam_id, e.exam_name, e.is_active,
       c.campus_id, c.campus_name, b.building_name, rm.room_number, es.room_id,
       es.session_date, to_char(es.session_date, 'Dy, Mon FMDD, YYYY') AS date_label,
       to_char(es.start_time, 'HH24:MI') AS start_time, to_char(es.end_time, 'HH24:MI') AS end_time,
       to_char(es.start_time, 'FMHH12:MI AM') AS start_label, to_char(es.end_time, 'FMHH12:MI AM') AS end_label,
       es.capacity, es.cancelled_at, es.proctor_id,
       f.first_name || ' ' || f.last_name AS proctor_name,
       (SELECT count(*)::int FROM registration x
         WHERE x.session_id = es.session_id AND x.cancelled_at IS NULL) AS booked,
       ((es.session_date + es.start_time) AT TIME ZONE '${TZ}') <= now() AS started
FROM exam_session es
JOIN exam e      ON e.exam_id = es.exam_id
JOIN room rm     ON rm.room_id = es.room_id
JOIN building b  ON b.building_id = rm.building_id
JOIN campus c    ON c.campus_id = b.campus_id
JOIN faculty f   ON f.nshe_id = es.proctor_id`;

// Sessions a student can pick: active exam, not cancelled, not started, not full (Req 6).
async function openSessions() {
  const { rows } = await q(`SELECT * FROM (${SESSION_SQL}) s
    WHERE s.is_active AND s.cancelled_at IS NULL AND NOT s.started AND s.booked < s.capacity
    ORDER BY s.session_date, s.start_time, s.campus_name`);
  return rows.map((s) => ({
    session_id: s.session_id, exam_id: s.exam_id,
    // Req 2, 14: campus, date, time and live seats left shown in the dropdown
    label: `${s.campus_name} · ${s.date_label} · ${s.start_label}–${s.end_label} · ${s.building_name} Rm ${s.room_number} · ${s.capacity - s.booked} of ${s.capacity} seats left`,
  }));
}

// ------------------------------------------------------------------ email
const REG_SQL = `
SELECT r.registration_id, st.first_name, st.last_name, st.csn_email, s.*
FROM registration r
JOIN student st ON st.nshe_id = r.student_id
JOIN (${SESSION_SQL}) s ON s.session_id = r.session_id`;

function fill(text, d) {
  const fields = {
    first_name: d.first_name, last_name: d.last_name, exam_name: d.exam_name,
    date: d.date_label, start_time: d.start_label, end_time: d.end_label,
    campus: d.campus_name, building: d.building_name, room: d.room_number, proctor: d.proctor_name,
  };
  return String(text).replace(/\{(\w+)\}/g, (m, k) => (k in fields ? fields[k] : m));
}

async function deliver(to, toName, subject, text) {
  const key = process.env.BREVO_API_KEY;
  const from = process.env.EMAIL_FROM;
  if (!key || !from) {
    console.log(`[email not configured] To: ${to}\nSubject: ${subject}\n${text}\n`);
    return true;
  }
  const r = await fetch('https://api.brevo.com/v3/smtp/email', {
    method: 'POST',
    headers: { 'api-key': key, 'content-type': 'application/json', accept: 'application/json' },
    body: JSON.stringify({
      sender: { email: from, name: process.env.EMAIL_FROM_NAME || 'CSN Exam Registration' },
      to: [{ email: to, name: toName }],
      subject,
      textContent: text,
    }),
  });
  if (!r.ok) {
    console.error('Brevo error', r.status, await r.text());
    return false;
  }
  return true;
}

// Sends one templated email for a registration and records it in EMAIL_LOG (Req 9, 10, 11).
async function sendTemplate(type, registrationId) {
  try {
    const t = (await q('SELECT * FROM email_template WHERE template_type = $1', [type])).rows[0];
    const d = (await q(`${REG_SQL} WHERE r.registration_id = $1`, [registrationId])).rows[0];
    if (!t || !d) return;
    const ok = await deliver(d.csn_email, `${d.first_name} ${d.last_name}`, fill(t.subject_line, d), fill(t.body_text, d));
    if (ok) await q('INSERT INTO email_log (registration_id, template_id) VALUES ($1, $2)', [registrationId, t.template_id]);
  } catch (e) {
    console.error('Email failed', e);
  }
}

// Req 11: 24-hour reminder for every active registration whose session starts within 24 hours.
let reminderRunning = false;
async function sendReminders() {
  if (reminderRunning) return 0;
  reminderRunning = true;
  try {
    const { rows } = await q(`
      SELECT r.registration_id FROM registration r
      JOIN exam_session es ON es.session_id = r.session_id
      WHERE r.cancelled_at IS NULL AND es.cancelled_at IS NULL
        AND ((es.session_date + es.start_time) AT TIME ZONE '${TZ}') > now()
        AND ((es.session_date + es.start_time) AT TIME ZONE '${TZ}') <= now() + interval '24 hours'
        AND NOT EXISTS (SELECT 1 FROM email_log l JOIN email_template t ON t.template_id = l.template_id
                        WHERE l.registration_id = r.registration_id AND t.template_type = 'Reminder')`);
    for (const r of rows) await sendTemplate('Reminder', r.registration_id);
    return rows.length;
  } catch (e) {
    console.error('Reminder job failed', e);
    return 0;
  } finally {
    reminderRunning = false;
  }
}

// ------------------------------------------------------------------ login (Req 3, 4)
app.get('/', (req, res) => {
  const u = req.session.user;
  if (u) return res.redirect(u.role === 'faculty' ? '/faculty' : '/student');
  res.send(page(req, 'Log in', `
<div class="login card">
  <h1>Log in</h1>
  <p class="muted">Students and faculty both log in here with their NSHE ID.</p>
  <form method="post" action="/login">
    <p><label for="id">NSHE ID</label><input id="id" name="nshe_id" inputmode="numeric" maxlength="10" pattern="[0-9]{10}" title="10 digits" required autofocus></p>
    <p><label for="pw">Password</label><input id="pw" name="password" type="password" required></p>
    <button type="submit">Log in</button>
  </form>
</div>`));
});

app.post('/login', wrap(async (req, res) => {
  const id = String(req.body.nshe_id || '').trim();
  const pw = String(req.body.password || '');
  // Only people in the loaded student/faculty files exist in these tables (Req 4, 17).
  let row = (await q('SELECT nshe_id, first_name, last_name, password_hash FROM student WHERE nshe_id = $1', [id])).rows[0];
  let role = 'student';
  if (!row) {
    row = (await q('SELECT nshe_id, first_name, last_name, password_hash FROM faculty WHERE nshe_id = $1', [id])).rows[0];
    role = 'faculty';
  }
  if (!row || !(await bcrypt.compare(pw, row.password_hash))) {
    return back(res, '/', { err: 'Login denied. That NSHE ID and password are not on the current student or faculty list.' });
  }
  req.session.user = { id: row.nshe_id, role, name: `${row.first_name} ${row.last_name}` };
  res.redirect(role === 'faculty' ? '/faculty' : '/student');
}));

app.get('/logout', (req, res) => { req.session = null; res.redirect('/'); });

// ------------------------------------------------------------------ student portal
app.get('/student', requireRole('student'), wrap(async (req, res) => {
  const sid = req.session.user.id;
  const exams = (await q('SELECT exam_id, exam_name FROM exam WHERE is_active ORDER BY exam_name')).rows;
  const sessions = await openSessions();
  // Req 1: registration history
  const history = (await q(`
    SELECT r.registration_id, r.cancelled_at AS reg_cancelled,
           to_char(r.registered_at AT TIME ZONE '${TZ}', 'Mon FMDD, YYYY FMHH12:MI AM') AS registered_label,
           s.*,
           ((s.session_date + s.start_time::time) AT TIME ZONE '${TZ}') - interval '5 minutes' > now() AS can_cancel
    FROM registration r JOIN (${SESSION_SQL}) s ON s.session_id = r.session_id
    WHERE r.student_id = $1
    ORDER BY r.registered_at DESC`, [sid])).rows;

  const status = (h) => {
    if (h.cancelled_at) return '<span class="tag red">Session cancelled</span>';
    if (h.reg_cancelled) return '<span class="tag grey">Cancelled</span>';
    if (h.started) return '<span class="tag grey">Session passed</span>';
    return '<span class="tag green">Registered</span>';
  };

  const histRows = history.map((h) => `<tr>
    <td>${esc(h.exam_name)}</td>
    <td>${esc(h.date_label)}<br><span class="muted">${esc(h.start_label)}–${esc(h.end_label)}</span></td>
    <td>${esc(h.campus_name)}<br><span class="muted">${esc(h.building_name)}, Rm ${esc(h.room_number)}</span></td>
    <td>${status(h)}</td>
    <td class="muted">${esc(h.registered_label)}</td>
    <td>${!h.reg_cancelled && !h.cancelled_at && h.can_cancel
      ? `<form class="inline" method="post" action="/student/cancel/${h.registration_id}" onsubmit="return confirm('Cancel this registration?')"><button class="sec">Cancel</button></form>`
      : ''}</td></tr>`).join('');

  res.send(page(req, 'Register', `
<h1>Register for a certification exam</h1>
<div class="card">
  <form method="post" action="/student/register">
    <div class="row">
      <div><label for="exam">Exam</label>
        <select id="exam" required><option value="">Choose an exam…</option>
        ${exams.map((e) => `<option value="${e.exam_id}">${esc(e.exam_name)}</option>`).join('')}</select></div>
      <div style="flex:2"><label for="session">Session</label>
        <select id="session" name="session_id" required disabled><option value="">Choose an exam first</option></select></div>
      <button id="go" type="submit" disabled>Register</button>
    </div>
    <p class="muted" id="seatnote">Seat counts update automatically. Full sessions are not shown.</p>
  </form>
</div>
<div class="card">
  <h2>My registrations</h2>
  ${history.length ? `<div class="tablewrap"><table><thead><tr><th>Exam</th><th>When</th><th>Where</th><th>Status</th><th>Registered</th><th></th></tr></thead><tbody>${histRows}</tbody></table></div>`
    : '<p class="muted">You have not registered for any exams yet.</p>'}
  <p class="muted">To change sessions, cancel your registration and register for a new session. Cancelling closes 5 minutes before the session starts.</p>
</div>
<script>
let sessions = ${JSON.stringify(sessions).replace(/</g, '\\u003c')};
const examSel = document.getElementById('exam'), sesSel = document.getElementById('session'), go = document.getElementById('go');
function draw() {
  const keep = sesSel.value, ex = examSel.value;
  const list = sessions.filter(s => String(s.exam_id) === ex);
  sesSel.innerHTML = '';
  if (!ex) { sesSel.add(new Option('Choose an exam first', '')); sesSel.disabled = true; go.disabled = true; return; }
  if (!list.length) { sesSel.add(new Option('No open sessions for this exam right now', '')); sesSel.disabled = true; go.disabled = true; return; }
  sesSel.add(new Option('Choose a session…', ''));
  list.forEach(s => sesSel.add(new Option(s.label, s.session_id)));
  sesSel.disabled = false;
  if (list.some(s => String(s.session_id) === keep)) sesSel.value = keep;
  go.disabled = !sesSel.value;
}
examSel.onchange = draw;
sesSel.onchange = () => { go.disabled = !sesSel.value; };
setInterval(async () => {
  try { const r = await fetch('/student/sessions.json'); if (r.ok) { sessions = await r.json(); draw(); } } catch (e) {}
}, 15000);
</script>`));
}));

app.get('/student/sessions.json', requireRole('student'), wrap(async (req, res) => {
  res.json(await openSessions());
}));

app.post('/student/register', requireRole('student'), wrap(async (req, res) => {
  const sessionId = parseInt(req.body.session_id, 10);
  if (!sessionId) return back(res, '/student', { err: 'Please choose a session.' });
  let regId;
  try {
    regId = (await q('INSERT INTO registration (student_id, session_id) VALUES ($1, $2) RETURNING registration_id',
      [req.session.user.id, sessionId])).rows[0].registration_id;
  } catch (e) {
    return back(res, '/student', { err: dbMessage(e) });
  }
  await sendTemplate('Confirmation', regId); // Req 9
  // On-screen confirmation that repeats exactly what the student selected
  const s = (await q(`SELECT * FROM (${SESSION_SQL}) s WHERE s.session_id = $1`, [sessionId])).rows[0];
  const details = s
    ? `You are registered for ${s.exam_name} on ${s.date_label}, ${s.start_label}–${s.end_label}, at the ${s.campus_name} campus, ${s.building_name}, Room ${s.room_number}.`
    : 'You are registered.';
  back(res, '/student', { ok: `${details} A confirmation email is on its way to your CSN email.` });
}));

app.post('/student/cancel/:id', requireRole('student'), wrap(async (req, res) => {
  // Req 7: allowed until 5 minutes before the session starts
  const { rows } = await q(`
    UPDATE registration r SET cancelled_at = now()
    FROM exam_session es
    WHERE r.registration_id = $1 AND r.student_id = $2 AND r.cancelled_at IS NULL
      AND es.session_id = r.session_id AND es.cancelled_at IS NULL
      AND ((es.session_date + es.start_time) AT TIME ZONE '${TZ}') - interval '5 minutes' > now()
    RETURNING r.registration_id`, [parseInt(req.params.id, 10), req.session.user.id]);
  if (!rows.length) return back(res, '/student', { err: 'That registration can no longer be cancelled (cancelling closes 5 minutes before the session starts).' });
  await sendTemplate('Cancellation', rows[0].registration_id);
  back(res, '/student', { ok: 'Your registration was cancelled. A cancellation email is on its way.' });
}));

// ------------------------------------------------------------------ faculty: sessions (Req 5, 8, 12, 13)
const isFac = requireRole('faculty');

async function roomOptions(selected) {
  const rooms = (await q(`SELECT rm.room_id, rm.room_number, b.building_name, c.campus_name
    FROM room rm JOIN building b ON b.building_id = rm.building_id JOIN campus c ON c.campus_id = b.campus_id
    ORDER BY c.campus_name, b.building_name, rm.room_number`)).rows;
  let out = '', group = null;
  for (const r of rooms) {
    const g = `${r.campus_name} — ${r.building_name}`;
    if (g !== group) { if (group) out += '</optgroup>'; out += `<optgroup label="${esc(g)}">`; group = g; }
    out += `<option value="${r.room_id}" ${r.room_id === selected ? 'selected' : ''}>${esc(r.campus_name)} · ${esc(r.building_name)} · Room ${esc(r.room_number)}</option>`;
  }
  return out + (group ? '</optgroup>' : '');
}

async function proctorOptions(selected) {
  const f = (await q('SELECT nshe_id, first_name, last_name FROM faculty ORDER BY last_name, first_name')).rows;
  return f.map((x) => `<option value="${x.nshe_id}" ${x.nshe_id === selected ? 'selected' : ''}>${esc(x.first_name)} ${esc(x.last_name)}</option>`).join('');
}

app.get('/faculty', isFac, wrap(async (req, res) => {
  const show = req.query.show === 'past' ? 'past' : 'upcoming';
  const sessions = (await q(`SELECT * FROM (${SESSION_SQL}) s WHERE ${show === 'past' ? 's.started' : 'NOT s.started'}
    ORDER BY s.session_date ${show === 'past' ? 'DESC' : 'ASC'}, s.start_time`)).rows;
  const exams = (await q('SELECT exam_id, exam_name FROM exam WHERE is_active ORDER BY exam_name')).rows;

  const rows = sessions.map((s) => `<tr>
    <td><a href="/faculty/session/${s.session_id}">${esc(s.exam_name)}</a></td>
    <td>${esc(s.date_label)}<br><span class="muted">${esc(s.start_label)}–${esc(s.end_label)}</span></td>
    <td>${esc(s.campus_name)}<br><span class="muted">${esc(s.building_name)}, Rm ${esc(s.room_number)}</span></td>
    <td>${esc(s.proctor_name)}</td>
    <td>${s.booked} / ${s.capacity}</td>
    <td>${s.cancelled_at ? '<span class="tag red">Cancelled</span>' : s.booked >= s.capacity ? '<span class="tag">Full</span>' : '<span class="tag green">Open</span>'}</td>
  </tr>`).join('');

  res.send(page(req, 'Sessions', `
<h1>Exam sessions</h1>
<div class="card">
  <h2>Create a session</h2>
  ${exams.length ? `<form method="post" action="/faculty/sessions">
    <div class="grid">
      <div><label>Exam</label><select name="exam_id" required>${exams.map((e) => `<option value="${e.exam_id}">${esc(e.exam_name)}</option>`).join('')}</select></div>
      <div style="grid-column:span 2"><label>Campus · Building · Room</label><select name="room_id" required>${await roomOptions()}</select></div>
      <div><label>Proctor</label><select name="proctor_id" required>${await proctorOptions()}</select></div>
      <div><label>Date</label><input type="date" name="session_date" required></div>
      <div><label>Start time</label><input type="time" name="start_time" required></div>
      <div><label>End time</label><input type="time" name="end_time" required></div>
      <div><label>Seats</label><input type="number" name="capacity" value="20" min="1" max="200" required></div>
    </div>
    <p><button type="submit">Create session</button></p>
  </form>` : '<p class="muted">Add an exam on the Exams page first.</p>'}
</div>
<div class="card">
  <div class="row" style="align-items:center"><h2 style="margin:0">${show === 'past' ? 'Past' : 'Upcoming'} sessions</h2>
  <a class="btn sec" href="/faculty${show === 'past' ? '' : '?show=past'}">Show ${show === 'past' ? 'upcoming' : 'past'}</a></div>
  ${sessions.length ? `<div class="tablewrap"><table><thead><tr><th>Exam</th><th>When</th><th>Where</th><th>Proctor</th><th>Booked</th><th>Status</th></tr></thead><tbody>${rows}</tbody></table></div>`
    : '<p class="muted">No sessions yet.</p>'}
</div>`, 'sessions'));
}));

app.post('/faculty/sessions', isFac, wrap(async (req, res) => {
  const b = req.body;
  try {
    await q(`INSERT INTO exam_session (exam_id, room_id, proctor_id, session_date, start_time, end_time, capacity)
             VALUES ($1, $2, $3, $4, $5, $6, $7)`,
      [b.exam_id, b.room_id, b.proctor_id, b.session_date, b.start_time, b.end_time, parseInt(b.capacity, 10) || 20]);
  } catch (e) {
    return back(res, '/faculty', { err: dbMessage(e) });
  }
  back(res, '/faculty', { ok: 'Session created.' });
}));

app.get('/faculty/session/:id', isFac, wrap(async (req, res) => {
  const id = parseInt(req.params.id, 10);
  const s = (await q(`SELECT * FROM (${SESSION_SQL}) s WHERE s.session_id = $1`, [id])).rows[0];
  if (!s) return back(res, '/faculty', { err: 'Session not found.' });
  const roster = (await q(`SELECT st.nshe_id, st.first_name, st.last_name, st.csn_email, r.cancelled_at,
      to_char(r.registered_at AT TIME ZONE '${TZ}', 'Mon FMDD FMHH12:MI AM') AS registered_label
    FROM registration r JOIN student st ON st.nshe_id = r.student_id
    WHERE r.session_id = $1 ORDER BY r.cancelled_at NULLS FIRST, st.last_name`, [id])).rows;
  const active = roster.filter((r) => !r.cancelled_at);
  const editable = !s.cancelled_at && !s.started;

  res.send(page(req, s.exam_name, `
<p><a href="/faculty">← All sessions</a></p>
<h1>${esc(s.exam_name)}</h1>
<div class="card">
  <p><strong>${esc(s.date_label)}</strong>, ${esc(s.start_label)}–${esc(s.end_label)}<br>
  ${esc(s.campus_name)} campus, ${esc(s.building_name)}, Room ${esc(s.room_number)}<br>
  Proctor: ${esc(s.proctor_name)} · Seats booked: <strong>${s.booked} / ${s.capacity}</strong>
  ${s.cancelled_at ? ' · <span class="tag red">Cancelled</span>' : ''}</p>
</div>
${editable ? `<div class="card">
  <h2>Change room, proctor or seats</h2>
  <p class="muted">Changing the room does not email students. The proctor tells students about a room swap directly.</p>
  <form method="post" action="/faculty/session/${s.session_id}/edit">
    <div class="grid">
      <div style="grid-column:span 2"><label>Campus · Building · Room</label><select name="room_id">${await roomOptions(s.room_id)}</select></div>
      <div><label>Proctor (one per session)</label><select name="proctor_id">${await proctorOptions(s.proctor_id)}</select></div>
      <div><label>Seats</label><input type="number" name="capacity" value="${s.capacity}" min="1" max="200"></div>
    </div>
    <p><button type="submit">Save changes</button></p>
  </form>
</div>
<div class="card">
  <h2>Cancel this session</h2>
  <p class="muted">All ${active.length} registered student(s) get the "Session cancelled" email and their registrations are released.</p>
  <form method="post" action="/faculty/session/${s.session_id}/cancel" onsubmit="return confirm('Cancel this session and email all registered students?')">
    <button class="danger">Cancel session</button>
  </form>
</div>` : ''}
<div class="card">
  <h2>Roster</h2>
  ${roster.length ? `<div class="tablewrap"><table><thead><tr><th>Student</th><th>NSHE ID</th><th>Email</th><th>Registered</th><th>Status</th></tr></thead><tbody>
  ${roster.map((r) => `<tr><td>${esc(r.last_name)}, ${esc(r.first_name)}</td><td>${esc(r.nshe_id)}</td><td>${esc(r.csn_email)}</td><td class="muted">${esc(r.registered_label)}</td>
    <td>${r.cancelled_at ? '<span class="tag grey">Cancelled</span>' : '<span class="tag green">Registered</span>'}</td></tr>`).join('')}
  </tbody></table></div>` : '<p class="muted">No one has registered yet.</p>'}
</div>`, 'sessions'));
}));

app.post('/faculty/session/:id/edit', isFac, wrap(async (req, res) => {
  const id = parseInt(req.params.id, 10);
  try {
    // Req 12: room swap sends no email
    await q('UPDATE exam_session SET room_id = $1, proctor_id = $2, capacity = $3 WHERE session_id = $4 AND cancelled_at IS NULL',
      [req.body.room_id, req.body.proctor_id, parseInt(req.body.capacity, 10), id]);
  } catch (e) {
    return back(res, `/faculty/session/${id}`, { err: dbMessage(e) });
  }
  back(res, `/faculty/session/${id}`, { ok: 'Session updated. No emails were sent.' });
}));

app.post('/faculty/session/:id/cancel', isFac, wrap(async (req, res) => {
  const id = parseInt(req.params.id, 10);
  const client = await pool.connect();
  let regs = [];
  try {
    await client.query('BEGIN');
    const u = await client.query('UPDATE exam_session SET cancelled_at = now() WHERE session_id = $1 AND cancelled_at IS NULL RETURNING session_id', [id]);
    if (u.rowCount) {
      regs = (await client.query('UPDATE registration SET cancelled_at = now() WHERE session_id = $1 AND cancelled_at IS NULL RETURNING registration_id', [id])).rows;
    }
    await client.query('COMMIT');
  } catch (e) {
    await client.query('ROLLBACK');
    return back(res, `/faculty/session/${id}`, { err: dbMessage(e) });
  } finally {
    client.release();
  }
  for (const r of regs) await sendTemplate('SessionCancelled', r.registration_id);
  back(res, `/faculty/session/${id}`, { ok: `Session cancelled. ${regs.length} student(s) were emailed.` });
}));

// ------------------------------------------------------------------ faculty: exams (Req 18)
app.get('/faculty/exams', isFac, wrap(async (req, res) => {
  const exams = (await q(`SELECT e.*, (SELECT count(*)::int FROM exam_session es WHERE es.exam_id = e.exam_id) AS sessions
    FROM exam e ORDER BY e.is_active DESC, e.exam_name`)).rows;
  res.send(page(req, 'Exams', `
<h1>Approved exams</h1>
<div class="card">
  <h2>Add an exam</h2>
  <form method="post" action="/faculty/exams"><div class="row">
    <div><label>Exam name</label><input name="exam_name" maxlength="100" required placeholder="e.g. Microsoft PowerPoint Associate"></div>
    <button type="submit">Add exam</button></div></form>
</div>
<div class="card">
  <h2>This semester's list</h2>
  <p class="muted">Only exams on the list appear for students. Removing an exam hides it right away.</p>
  <div class="tablewrap"><table><thead><tr><th>Exam</th><th>Sessions</th><th>Status</th><th></th></tr></thead><tbody>
  ${exams.map((e) => `<tr><td>${esc(e.exam_name)}</td><td>${e.sessions}</td>
    <td>${e.is_active ? '<span class="tag green">On the list</span>' : '<span class="tag grey">Removed</span>'}</td>
    <td><form class="inline" method="post" action="/faculty/exams/${e.exam_id}/toggle"><button class="sec">${e.is_active ? 'Remove from list' : 'Add back'}</button></form></td></tr>`).join('')}
  </tbody></table></div>
</div>`, 'exams'));
}));

app.post('/faculty/exams', isFac, wrap(async (req, res) => {
  const name = String(req.body.exam_name || '').trim();
  if (!name) return back(res, '/faculty/exams', { err: 'Enter an exam name.' });
  try {
    await q('INSERT INTO exam (exam_name) VALUES ($1)', [name]);
  } catch (e) {
    return back(res, '/faculty/exams', { err: e.code === '23505' ? 'That exam is already on the list.' : dbMessage(e) });
  }
  back(res, '/faculty/exams', { ok: `Added ${name}.` });
}));

app.post('/faculty/exams/:id/toggle', isFac, wrap(async (req, res) => {
  await q('UPDATE exam SET is_active = NOT is_active WHERE exam_id = $1', [parseInt(req.params.id, 10)]);
  back(res, '/faculty/exams', { ok: 'Exam list updated.' });
}));

// ------------------------------------------------------------------ faculty: email templates (Req 10, 11)
const TEMPLATE_INFO = {
  Confirmation: 'Sent automatically when a student registers.',
  Cancellation: 'Sent automatically when a student cancels.',
  Reminder: 'Sent automatically about 24 hours before the session.',
  SessionCancelled: 'Sent automatically to every registered student when faculty cancel a session.',
};

app.get('/faculty/templates', isFac, wrap(async (req, res) => {
  const ts = (await q(`SELECT t.*, f.first_name || ' ' || f.last_name AS editor,
      to_char(t.updated_at AT TIME ZONE '${TZ}', 'Mon FMDD, YYYY FMHH12:MI AM') AS updated_label
    FROM email_template t LEFT JOIN faculty f ON f.nshe_id = t.updated_by
    ORDER BY array_position(ARRAY['Confirmation','Cancellation','Reminder','SessionCancelled']::varchar[], t.template_type)`)).rows;
  res.send(page(req, 'Email templates', `
<h1>Email templates</h1>
<p class="muted">Merge fields filled in for each student: <code>{first_name}</code> <code>{last_name}</code> <code>{exam_name}</code> <code>{date}</code> <code>{start_time}</code> <code>{end_time}</code> <code>{campus}</code> <code>{building}</code> <code>{room}</code> <code>{proctor}</code></p>
${ts.map((t) => `<div class="card">
  <h2>${esc(t.template_type === 'SessionCancelled' ? 'Session cancelled' : t.template_type)}</h2>
  <p class="muted">${TEMPLATE_INFO[t.template_type]} Last edited ${esc(t.updated_label)}${t.editor ? ' by ' + esc(t.editor) : ''}.</p>
  <form method="post" action="/faculty/templates/${t.template_id}">
    <p><label>Subject</label><input name="subject_line" value="${esc(t.subject_line)}" maxlength="200" required></p>
    <p><label>Body</label><textarea name="body_text" required>${esc(t.body_text)}</textarea></p>
    <button type="submit">Save template</button>
  </form></div>`).join('')}`, 'templates'));
}));

app.post('/faculty/templates/:id', isFac, wrap(async (req, res) => {
  await q('UPDATE email_template SET subject_line = $1, body_text = $2, updated_by = $3, updated_at = now() WHERE template_id = $4',
    [String(req.body.subject_line || '').trim(), String(req.body.body_text || ''), req.session.user.id, parseInt(req.params.id, 10)]);
  back(res, '/faculty/templates', { ok: 'Template saved. The next emails will use the new wording.' });
}));

// ------------------------------------------------------------------ faculty: reports (Req 16)
async function reportRows(f) {
  const where = [], params = [];
  const add = (sql, v) => { params.push(v); where.push(sql.replace('?', '$' + params.length)); };
  if (f.exam_id) add('s.exam_id = ?', parseInt(f.exam_id, 10));
  if (f.campus_id) add('s.campus_id = ?', parseInt(f.campus_id, 10));
  if (f.proctor_id) add('s.proctor_id = ?', f.proctor_id);
  if (f.student) add("(st.nshe_id = ?::text OR (st.first_name || ' ' || st.last_name) ILIKE '%' || $" + (params.length + 1) + "::text || '%')", String(f.student).trim());
  if (f.from) add('s.session_date >= ?', f.from);
  if (f.to) add('s.session_date <= ?', f.to);
  const sql = `
    SELECT st.last_name || ', ' || st.first_name AS student, st.nshe_id, st.csn_email, s.exam_name, s.campus_name,
           s.building_name, s.room_number, s.date_label, s.session_date, s.start_label || '–' || s.end_label AS time,
           s.proctor_name,
           CASE WHEN s.cancelled_at IS NOT NULL THEN 'Session cancelled'
                WHEN r.cancelled_at IS NOT NULL THEN 'Cancelled'
                WHEN s.started THEN 'Session passed' ELSE 'Registered' END AS status
    FROM registration r JOIN student st ON st.nshe_id = r.student_id
    JOIN (${SESSION_SQL}) s ON s.session_id = r.session_id
    ${where.length ? 'WHERE ' + where.join(' AND ') : ''}
    ORDER BY s.session_date, s.start_time, s.exam_name, st.last_name`;
  return (await q(sql, params)).rows;
}

const REPORT_COLS = [['student', 'Student'], ['nshe_id', 'NSHE ID'], ['exam_name', 'Exam'], ['campus_name', 'Campus'],
  ['building_name', 'Building'], ['room_number', 'Room'], ['date_label', 'Date'], ['time', 'Time'],
  ['proctor_name', 'Proctor'], ['status', 'Status']];

app.get('/faculty/reports', isFac, wrap(async (req, res) => {
  const f = req.query;
  const exams = (await q('SELECT exam_id, exam_name FROM exam ORDER BY exam_name')).rows;
  const campuses = (await q('SELECT campus_id, campus_name FROM campus ORDER BY campus_name')).rows;
  const fac = (await q('SELECT nshe_id, first_name, last_name FROM faculty ORDER BY last_name')).rows;
  const run = 'run' in f;
  const rows = run ? await reportRows(f) : [];
  const opt = (v, cur, t) => `<option value="${esc(v)}" ${String(v) === String(cur || '') ? 'selected' : ''}>${esc(t)}</option>`;
  const qs = new URLSearchParams(Object.entries(f).filter(([k, v]) => v && k !== 'run' && k !== 'ok' && k !== 'err')).toString();

  res.send(page(req, 'Reports', `
<h1>Reports</h1>
<div class="card">
  <form method="get" action="/faculty/reports">
    <input type="hidden" name="run" value="1">
    <div class="grid">
      <div><label>Exam</label><select name="exam_id"><option value="">All exams</option>${exams.map((e) => opt(e.exam_id, f.exam_id, e.exam_name)).join('')}</select></div>
      <div><label>Location</label><select name="campus_id"><option value="">All campuses</option>${campuses.map((c) => opt(c.campus_id, f.campus_id, c.campus_name)).join('')}</select></div>
      <div><label>Instructor / proctor</label><select name="proctor_id"><option value="">All</option>${fac.map((x) => opt(x.nshe_id, f.proctor_id, x.first_name + ' ' + x.last_name)).join('')}</select></div>
      <div><label>Student (name or NSHE ID)</label><input name="student" value="${esc(f.student)}"></div>
      <div><label>From date</label><input type="date" name="from" value="${esc(f.from)}"></div>
      <div><label>To date</label><input type="date" name="to" value="${esc(f.to)}"></div>
    </div>
    <p><button type="submit">Run report</button></p>
  </form>
</div>
${run ? `<div class="card">
  <div class="row" style="align-items:center"><h2 style="margin:0">${rows.length} registration(s)</h2>
    <a class="btn sec" href="/faculty/reports/export?format=csv&${qs}">Export CSV</a>
    <a class="btn sec" href="/faculty/reports/export?format=xlsx&${qs}">Export Excel</a>
    <a class="btn sec" href="/faculty/reports/export?format=pdf&${qs}">Export PDF</a></div>
  ${rows.length ? `<div class="tablewrap" style="margin-top:12px"><table><thead><tr>${REPORT_COLS.map(([, h]) => `<th>${h}</th>`).join('')}</tr></thead><tbody>
  ${rows.map((r) => `<tr>${REPORT_COLS.map(([k]) => `<td>${esc(r[k])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`
    : '<p class="muted">No registrations match these filters.</p>'}
</div>` : ''}`, 'reports'));
}));

app.get('/faculty/reports/export', isFac, wrap(async (req, res) => {
  const rows = await reportRows(req.query);
  const stamp = new Date().toISOString().slice(0, 10);
  const fmt = req.query.format;
  if (fmt === 'xlsx') {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Registrations');
    ws.columns = REPORT_COLS.map(([k, h]) => ({ header: h, key: k, width: Math.max(12, h.length + 4) }));
    rows.forEach((r) => ws.addRow(r));
    ws.getRow(1).font = { bold: true };
    ws.columns.forEach((c) => { let m = c.header.length; c.eachCell((cell) => { m = Math.max(m, String(cell.value ?? '').length); }); c.width = Math.min(m + 2, 45); });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="exam-registrations-${stamp}.xlsx"`);
    return res.send(Buffer.from(await wb.xlsx.writeBuffer()));
  }
  if (fmt === 'pdf') {
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="exam-registrations-${stamp}.pdf"`);
    const doc = new PDFDocument({ size: 'LETTER', layout: 'landscape', margin: 36 });
    doc.pipe(res);
    doc.fontSize(16).text('CSN Certification Exam Registrations', { continued: false });
    doc.fontSize(9).fillColor('#555').text(`Generated ${new Date().toLocaleString('en-US', { timeZone: TZ })} · ${rows.length} registration(s)`);
    doc.moveDown(0.8).fillColor('#000');
    const cols = [['student', 110], ['nshe_id', 62], ['exam_name', 120], ['campus_name', 80], ['building_name', 80],
      ['room_number', 40], ['date_label', 80], ['time', 82], ['status', 66]];
    const heads = { student: 'Student', nshe_id: 'NSHE ID', exam_name: 'Exam', campus_name: 'Campus', building_name: 'Building',
      room_number: 'Room', date_label: 'Date', time: 'Time', status: 'Status' };
    const drawRow = (vals, bold) => {
      const y = doc.y; let x = 36, h = 0;
      doc.font(bold ? 'Helvetica-Bold' : 'Helvetica').fontSize(8);
      cols.forEach(([k, w]) => { h = Math.max(h, doc.heightOfString(String(vals[k] ?? ''), { width: w - 4 })); });
      if (y + h > doc.page.height - 40) { doc.addPage(); return drawRow(vals, bold); }
      cols.forEach(([k, w]) => { doc.text(String(vals[k] ?? ''), x, y, { width: w - 4 }); x += w; });
      doc.y = y + h + 4; doc.x = 36;
      doc.moveTo(36, doc.y - 2).lineTo(36 + cols.reduce((a, [, w]) => a + w, 0), doc.y - 2).strokeColor('#ddd').stroke();
    };
    drawRow(heads, true);
    rows.forEach((r) => drawRow(r, false));
    return doc.end();
  }
  const csvCell = (v) => { const s = String(v ?? ''); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
  const csv = [REPORT_COLS.map(([, h]) => h).join(',')]
    .concat(rows.map((r) => REPORT_COLS.map(([k]) => csvCell(r[k])).join(','))).join('\r\n');
  res.setHeader('Content-Type', 'text/csv');
  res.setHeader('Content-Disposition', `attachment; filename="exam-registrations-${stamp}.csv"`);
  res.send(csv);
}));

// ------------------------------------------------------------------ faculty: semester data (Req 17, 19)
function parseCsv(text) {
  const rows = []; let row = [], cell = '', inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; } else if (ch === '"') inQ = false; else cell += ch;
    } else if (ch === '"') inQ = true;
    else if (ch === ',') { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += ch;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => c.trim() !== ''));
}

async function loadPeople(table, text) {
  const rows = parseCsv(String(text || '').replace(/^﻿/, ''));
  if (!rows.length) return { err: 'The file is empty.' };
  const head = rows[0].map((h) => h.trim().toLowerCase());
  const need = ['nshe_id', 'first_name', 'last_name', 'csn_email', 'password'];
  const missing = need.filter((n) => !head.includes(n));
  if (missing.length) return { err: `The file needs these column headings: ${need.join(', ')}. Missing: ${missing.join(', ')}.` };
  const idx = Object.fromEntries(need.map((n) => [n, head.indexOf(n)]));
  const people = [], problems = [];
  rows.slice(1).forEach((r, i) => {
    const p = Object.fromEntries(need.map((n) => [n, String(r[idx[n]] ?? '').trim()]));
    if (!/^[0-9]{10}$/.test(p.nshe_id)) problems.push(`Line ${i + 2}: NSHE ID must be exactly 10 digits`);
    else if (!p.first_name || !p.last_name || !/^\S+@\S+\.\S+$/.test(p.csn_email) || !p.password) problems.push(`Line ${i + 2}: missing name, email or password`);
    else people.push(p);
  });
  if (problems.length) return { err: `Nothing was loaded. Fix these lines and try again: ${problems.slice(0, 5).join('; ')}${problems.length > 5 ? '…' : ''}` };
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    for (const p of people) {
      const hash = await bcrypt.hash(p.password, 10);
      await client.query(`INSERT INTO ${table} (nshe_id, first_name, last_name, csn_email, password_hash) VALUES ($1,$2,$3,$4,$5)
        ON CONFLICT (nshe_id) DO UPDATE SET first_name = EXCLUDED.first_name, last_name = EXCLUDED.last_name,
          csn_email = EXCLUDED.csn_email, password_hash = EXCLUDED.password_hash`,
        [p.nshe_id, p.first_name, p.last_name, p.csn_email.toLowerCase(), hash]);
    }
    await client.query('COMMIT');
  } catch (e) {
    await client.query('ROLLBACK');
    return { err: e.code === '23505' ? 'Two people in the file share the same email, or an email belongs to someone else already loaded. Nothing was loaded.' : dbMessage(e) };
  } finally {
    client.release();
  }
  return { ok: `Loaded ${people.length} ${table === 'student' ? 'student' : 'faculty'} record(s).` };
}

app.get('/faculty/data', isFac, wrap(async (req, res) => {
  const counts = (await q(`SELECT (SELECT count(*) FROM student)::int AS students, (SELECT count(*) FROM faculty)::int AS faculty,
    (SELECT count(*) FROM exam_session)::int AS sessions, (SELECT count(*) FROM registration)::int AS registrations`)).rows[0];
  const log = (await q(`SELECT to_char(l.sent_at AT TIME ZONE '${TZ}', 'Mon FMDD FMHH12:MI AM') AS sent, t.template_type,
      st.first_name || ' ' || st.last_name AS student, st.csn_email, e.exam_name
    FROM email_log l JOIN email_template t ON t.template_id = l.template_id
    JOIN registration r ON r.registration_id = l.registration_id JOIN student st ON st.nshe_id = r.student_id
    JOIN exam_session es ON es.session_id = r.session_id JOIN exam e ON e.exam_id = es.exam_id
    ORDER BY l.sent_at DESC LIMIT 25`)).rows;
  const uploader = (kind) => `
    <form method="post" action="/faculty/data/${kind}" onsubmit="return !!this.csv.value || (alert('Choose a file first'), false)">
      <div class="row"><div><label>${kind === 'students' ? 'Student' : 'Faculty'} file (.csv)</label>
      <input type="file" accept=".csv,text/csv" onchange="const f=this.files[0],t=this.form.csv;if(f){const r=new FileReader();r.onload=()=>t.value=r.result;r.readAsText(f);}"></div>
      <input type="hidden" name="csv"><button type="submit">Load ${kind}</button></div>
    </form>`;

  res.send(page(req, 'Semester data', `
<h1>Semester data</h1>
<div class="card">
  <p>Right now: <strong>${counts.students}</strong> students · <strong>${counts.faculty}</strong> faculty · <strong>${counts.sessions}</strong> sessions · <strong>${counts.registrations}</strong> registrations</p>
  <p class="muted">Only people in these files can log in. Each file is a CSV with the headings <code>nshe_id,first_name,last_name,csn_email,password</code>. Loading a file adds new people and updates anyone already listed.</p>
  ${uploader('students')}
  <div style="height:12px"></div>
  ${uploader('faculty')}
</div>
<div class="card">
  <h2>24-hour reminders</h2>
  <p class="muted">Reminders go out automatically about 24 hours before each session. You can also send any that are due right now.</p>
  <form method="post" action="/faculty/data/reminders"><button class="sec">Send due reminders now</button></form>
</div>
<div class="card">
  <h2>Recent emails</h2>
  ${log.length ? `<div class="tablewrap"><table><thead><tr><th>Sent</th><th>Type</th><th>Student</th><th>Exam</th></tr></thead><tbody>
  ${log.map((l) => `<tr><td class="muted">${esc(l.sent)}</td><td>${esc(l.template_type)}</td><td>${esc(l.student)}<br><span class="muted">${esc(l.csn_email)}</span></td><td>${esc(l.exam_name)}</td></tr>`).join('')}
  </tbody></table></div>` : '<p class="muted">No emails sent yet.</p>'}
</div>
<div class="card">
  <h2>End of semester: wipe all data</h2>
  <p class="muted">Deletes every student, session, registration and email record, and every faculty account except yours. The exam list, rooms and email templates stay. Load the new semester's files afterwards.</p>
  <form method="post" action="/faculty/data/wipe">
    <div class="row"><div><label>Type WIPE to confirm</label><input name="confirm" autocomplete="off"></div>
    <button class="danger">Wipe semester data</button></div>
  </form>
</div>`, 'data'));
}));

app.post('/faculty/data/students', isFac, wrap(async (req, res) => back(res, '/faculty/data', await loadPeople('student', req.body.csv))));
app.post('/faculty/data/faculty', isFac, wrap(async (req, res) => back(res, '/faculty/data', await loadPeople('faculty', req.body.csv))));

app.post('/faculty/data/reminders', isFac, wrap(async (req, res) => {
  const n = await sendReminders();
  back(res, '/faculty/data', { ok: `${n} reminder email(s) sent.` });
}));

app.post('/faculty/data/wipe', isFac, wrap(async (req, res) => {
  if (String(req.body.confirm || '').trim() !== 'WIPE') return back(res, '/faculty/data', { err: 'Type WIPE to confirm.' });
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query('DELETE FROM email_log');
    await client.query('DELETE FROM registration');
    await client.query('DELETE FROM exam_session');
    await client.query('DELETE FROM student');
    await client.query('UPDATE email_template SET updated_by = NULL WHERE updated_by <> $1', [req.session.user.id]);
    await client.query('DELETE FROM faculty WHERE nshe_id <> $1', [req.session.user.id]);
    await client.query('COMMIT');
  } catch (e) {
    await client.query('ROLLBACK');
    return back(res, '/faculty/data', { err: dbMessage(e) });
  } finally {
    client.release();
  }
  back(res, '/faculty/data', { ok: 'Semester data wiped. Load the new student and faculty files.' });
}));

// Optional: lets a free outside scheduler (e.g. cron-job.org) wake the app and send reminders.
app.get('/cron/reminders', wrap(async (req, res) => {
  if (!process.env.CRON_KEY || req.query.key !== process.env.CRON_KEY) return res.status(403).send('Forbidden');
  res.send(`${await sendReminders()} reminder(s) sent`);
}));

app.get('/health', (req, res) => res.send('ok'));

app.use((err, req, res, next) => {
  console.error(err);
  res.status(500).send(page(req, 'Error', '<div class="card"><h1>Something went wrong</h1><p>Please go back and try again.</p><p><a href="/">Home</a></p></div>'));
});

// ------------------------------------------------------------------ first-run demo data
async function seedDemo() {
  const { rows } = await q('SELECT (SELECT count(*) FROM faculty)::int AS f, (SELECT count(*) FROM student)::int AS s');
  if (rows[0].f > 0 || rows[0].s > 0) return;
  console.log('Empty database: creating demo accounts and sessions.');
  const hash = await bcrypt.hash(process.env.DEMO_PASSWORD || 'Password123', 10);
  // DEMO_EMAIL lets you receive the demo students' emails, e.g. you@gmail.com -> you+student1@gmail.com
  const demo = process.env.DEMO_EMAIL;
  const mail = (tag, fallback) => {
    if (!demo || !demo.includes('@')) return fallback;
    const [user, domain] = demo.split('@');
    return `${user}+${tag}@${domain}`.toLowerCase();
  };
  const fac = [['1000000001', 'Pat', 'Morgan'], ['1000000002', 'Miguel', 'Torres'], ['1000000003', 'Dana', 'Whitfield']];
  for (const [id, fn, ln] of fac) {
    await q('INSERT INTO faculty VALUES ($1,$2,$3,$4,$5)', [id, fn, ln, mail('faculty' + id.slice(-1), `${fn}.${ln}@faculty.example.com`.toLowerCase()), hash]);
  }
  const stu = [['2000000001', 'Alex', 'Rivera'], ['2000000002', 'Jordan', 'Lee'], ['2000000003', 'Sam', 'Patel'],
    ['2000000004', 'Taylor', 'Nguyen'], ['2000000005', 'Chris', 'Okafor']];
  for (const [id, fn, ln] of stu) {
    await q('INSERT INTO student VALUES ($1,$2,$3,$4,$5)', [id, fn, ln, mail('student' + id.slice(-1), `${fn}.${ln}@student.example.com`.toLowerCase()), hash]);
  }
  // A few sessions over the next two weeks (dates relative to today in Las Vegas time).
  const plan = [
    ['Microsoft Excel Associate', 'D101', 3, '09:00', '11:00', 20],
    ['Microsoft Excel Associate', 'E110', 5, '13:00', '15:00', 20],
    ['CompTIA Security+', 'K201', 4, '10:00', '12:30', 20],
    ['CompTIA A+ Core 1', 'B140', 6, '17:30', '19:30', 20],
    ['Cisco CCNA', 'T120', 8, '09:00', '11:00', 3],
    ['Microsoft Word Associate', 'C225', 2, '14:00', '15:30', 20],
    ['AWS Certified Cloud Practitioner', 'E112', 10, '18:00', '19:30', 20],
  ];
  for (const [exam, room, days, st, en, cap] of plan) {
    await q(`INSERT INTO exam_session (exam_id, room_id, proctor_id, session_date, start_time, end_time, capacity)
      SELECT e.exam_id, rm.room_id, $3, (now() AT TIME ZONE '${TZ}')::date + $4::int, $5, $6, $7
      FROM exam e, room rm WHERE e.exam_name = $1 AND rm.room_number = $2`,
      [exam, room, fac[days % 3][0], days, st, en, cap]);
  }
}

pool.query('SELECT 1 FROM email_template LIMIT 1')
  .then(seedDemo)
  .then(() => {
    app.listen(PORT, () => console.log(`Exam registration running on port ${PORT}`));
    sendReminders();
    setInterval(sendReminders, 15 * 60 * 1000);
  })
  .catch((e) => {
    console.error('Could not reach the database or the tables are missing. Did you run schema.sql in Supabase?', e.message);
    process.exit(1);
  });
