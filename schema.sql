-- CSN Certification Exam Registration System
-- Database schema (PostgreSQL / Supabase), matches the Data Design Document.
-- Paste this whole file into Supabase > SQL Editor and click Run.
-- It is safe to run again: it drops and recreates everything.

DROP TABLE IF EXISTS email_log, email_template, registration, exam_session,
  exam, room, building, campus, faculty, student CASCADE;

-- People (loaded from the demographic files each semester) --------------
CREATE TABLE student (
  nshe_id       CHAR(10) PRIMARY KEY CHECK (nshe_id ~ '^[0-9]{10}$'),
  first_name    VARCHAR(50)  NOT NULL,
  last_name     VARCHAR(50)  NOT NULL,
  csn_email     VARCHAR(100) NOT NULL UNIQUE,
  password_hash VARCHAR(255) NOT NULL
);

CREATE TABLE faculty (
  nshe_id       CHAR(10) PRIMARY KEY CHECK (nshe_id ~ '^[0-9]{10}$'),
  first_name    VARCHAR(50)  NOT NULL,
  last_name     VARCHAR(50)  NOT NULL,
  csn_email     VARCHAR(100) NOT NULL UNIQUE,
  password_hash VARCHAR(255) NOT NULL
);

-- Locations -------------------------------------------------------------
CREATE TABLE campus (
  campus_id   SERIAL PRIMARY KEY,
  campus_name VARCHAR(50) NOT NULL UNIQUE
);

CREATE TABLE building (
  building_id   SERIAL PRIMARY KEY,
  campus_id     INT NOT NULL REFERENCES campus(campus_id),
  building_name VARCHAR(50) NOT NULL,
  UNIQUE (campus_id, building_name)
);

CREATE TABLE room (
  room_id     SERIAL PRIMARY KEY,
  building_id INT NOT NULL REFERENCES building(building_id),
  room_number VARCHAR(10) NOT NULL,
  UNIQUE (building_id, room_number)
);

-- Exams and sessions ----------------------------------------------------
CREATE TABLE exam (
  exam_id   SERIAL PRIMARY KEY,
  exam_name VARCHAR(100) NOT NULL UNIQUE,
  is_active BOOLEAN NOT NULL DEFAULT TRUE
);

CREATE TABLE exam_session (
  session_id   SERIAL PRIMARY KEY,
  exam_id      INT      NOT NULL REFERENCES exam(exam_id),
  room_id      INT      NOT NULL REFERENCES room(room_id),
  proctor_id   CHAR(10) NOT NULL REFERENCES faculty(nshe_id),   -- exactly one proctor (Req 13)
  session_date DATE     NOT NULL,
  start_time   TIME     NOT NULL,
  end_time     TIME     NOT NULL,
  capacity     INT      NOT NULL DEFAULT 20 CHECK (capacity > 0),
  cancelled_at TIMESTAMPTZ,
  CHECK (end_time > start_time)
);

CREATE TABLE registration (
  registration_id SERIAL PRIMARY KEY,
  student_id      CHAR(10) NOT NULL REFERENCES student(nshe_id) ON DELETE CASCADE,
  session_id      INT      NOT NULL REFERENCES exam_session(session_id) ON DELETE CASCADE,
  registered_at   TIMESTAMPTZ NOT NULL DEFAULT now(),
  cancelled_at    TIMESTAMPTZ
);

-- Email -----------------------------------------------------------------
CREATE TABLE email_template (
  template_id   SERIAL PRIMARY KEY,
  template_type VARCHAR(30) NOT NULL UNIQUE
    CHECK (template_type IN ('Confirmation','Cancellation','Reminder','SessionCancelled')),
  subject_line  VARCHAR(200) NOT NULL,
  body_text     TEXT NOT NULL,
  updated_by    CHAR(10) REFERENCES faculty(nshe_id) ON DELETE SET NULL,
  updated_at    TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE email_log (
  email_id        SERIAL PRIMARY KEY,
  registration_id INT NOT NULL REFERENCES registration(registration_id) ON DELETE CASCADE,
  template_id     INT NOT NULL REFERENCES email_template(template_id),
  sent_at         TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- Integrity rules (triggers) ---------------------------------------------

-- Req 1, 15: one NON-cancelled registration per student per exam name.
--   A cancelled registration does not count, so cancel + re-register works.
-- Req 5, 6:  seats never exceed capacity.
-- Also blocks registering for a cancelled or already-started session.
CREATE OR REPLACE FUNCTION check_registration() RETURNS trigger AS $$
DECLARE
  s       exam_session%ROWTYPE;
  booked  INT;
BEGIN
  -- lock the session row so two students can't grab the last seat at once
  SELECT * INTO s FROM exam_session WHERE session_id = NEW.session_id FOR UPDATE;
  PERFORM pg_advisory_xact_lock(hashtext(NEW.student_id));

  IF s.cancelled_at IS NOT NULL THEN
    RAISE EXCEPTION 'This session has been cancelled.';
  END IF;

  IF (s.session_date + s.start_time) AT TIME ZONE 'America/Los_Angeles' <= now() THEN
    RAISE EXCEPTION 'This session has already started.';
  END IF;

  IF EXISTS (
    SELECT 1 FROM registration r
    JOIN exam_session es ON es.session_id = r.session_id
    WHERE r.student_id = NEW.student_id
      AND r.cancelled_at IS NULL
      AND es.exam_id = s.exam_id
  ) THEN
    RAISE EXCEPTION 'You are already registered for this exam. Cancel that registration first to choose a different session.';
  END IF;

  SELECT count(*) INTO booked FROM registration
  WHERE session_id = NEW.session_id AND cancelled_at IS NULL;
  IF booked >= s.capacity THEN
    RAISE EXCEPTION 'This session is full.';
  END IF;

  RETURN NEW;
END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER trg_check_registration
BEFORE INSERT ON registration
FOR EACH ROW EXECUTE FUNCTION check_registration();

-- Req 8: no overlapping bookings in the same room on the same date.
CREATE OR REPLACE FUNCTION check_room_overlap() RETURNS trigger AS $$
BEGIN
  IF NEW.cancelled_at IS NULL AND EXISTS (
    SELECT 1 FROM exam_session o
    WHERE o.room_id = NEW.room_id
      AND o.session_date = NEW.session_date
      AND o.cancelled_at IS NULL
      AND o.session_id <> COALESCE(NEW.session_id, -1)
      AND o.start_time < NEW.end_time
      AND NEW.start_time < o.end_time
  ) THEN
    RAISE EXCEPTION 'That room is already booked during that time.';
  END IF;
  RETURN NEW;
END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER trg_check_room_overlap
BEFORE INSERT OR UPDATE OF room_id, session_date, start_time, end_time, cancelled_at
ON exam_session
FOR EACH ROW EXECUTE FUNCTION check_room_overlap();

-- Seats can't be lowered below what's already booked.
CREATE OR REPLACE FUNCTION check_capacity_change() RETURNS trigger AS $$
BEGIN
  IF NEW.capacity < (SELECT count(*) FROM registration
                     WHERE session_id = NEW.session_id AND cancelled_at IS NULL) THEN
    RAISE EXCEPTION 'Capacity cannot be lower than the number of seats already booked.';
  END IF;
  RETURN NEW;
END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER trg_check_capacity_change
BEFORE UPDATE OF capacity ON exam_session
FOR EACH ROW EXECUTE FUNCTION check_capacity_change();

-- Block Supabase's public REST API from these tables. The app connects
-- as the database owner, which is not affected.
ALTER TABLE student        ENABLE ROW LEVEL SECURITY;
ALTER TABLE faculty        ENABLE ROW LEVEL SECURITY;
ALTER TABLE campus         ENABLE ROW LEVEL SECURITY;
ALTER TABLE building       ENABLE ROW LEVEL SECURITY;
ALTER TABLE room           ENABLE ROW LEVEL SECURITY;
ALTER TABLE exam           ENABLE ROW LEVEL SECURITY;
ALTER TABLE exam_session   ENABLE ROW LEVEL SECURITY;
ALTER TABLE registration   ENABLE ROW LEVEL SECURITY;
ALTER TABLE email_template ENABLE ROW LEVEL SECURITY;
ALTER TABLE email_log      ENABLE ROW LEVEL SECURITY;

-- Starting data -------------------------------------------------------------
INSERT INTO campus (campus_name) VALUES
  ('West Charleston'), ('North Las Vegas'), ('Henderson');

INSERT INTO building (campus_id, building_name) VALUES
  (1, 'Building D'), (1, 'Building K'),
  (2, 'Building E'), (2, 'Telecommunications Building'),
  (3, 'Building B'), (3, 'Building C');

INSERT INTO room (building_id, room_number) VALUES
  (1, 'D101'), (1, 'D102'), (2, 'K201'),
  (3, 'E110'), (3, 'E112'), (4, 'T120'),
  (5, 'B140'), (6, 'C225'), (6, 'C226');

INSERT INTO exam (exam_name) VALUES
  ('Microsoft Excel Associate'),
  ('Microsoft Word Associate'),
  ('CompTIA A+ Core 1'),
  ('CompTIA Security+'),
  ('Cisco CCNA'),
  ('AWS Certified Cloud Practitioner');

INSERT INTO email_template (template_type, subject_line, body_text) VALUES
('Confirmation',
 'You are registered: {exam_name} on {date}',
 'Hi {first_name},

You are registered for {exam_name}.

Date: {date}
Time: {start_time} - {end_time}
Location: {campus} campus, {building}, Room {room}
Proctor: {proctor}

Please arrive 10 minutes early with your photo ID.
To change sessions, cancel this registration and register for a new session.

CSN CIT Department'),
('Cancellation',
 'Registration cancelled: {exam_name} on {date}',
 'Hi {first_name},

Your registration for {exam_name} on {date} at {start_time} ({campus} campus, {building}, Room {room}) has been cancelled.

You can register for another session at any time.

CSN CIT Department'),
('Reminder',
 'Reminder: {exam_name} tomorrow at {start_time}',
 'Hi {first_name},

This is a reminder that your {exam_name} exam is coming up.

Date: {date}
Time: {start_time} - {end_time}
Location: {campus} campus, {building}, Room {room}

Bring your photo ID and arrive 10 minutes early.

CSN CIT Department'),
('SessionCancelled',
 'Session cancelled: {exam_name} on {date}',
 'Hi {first_name},

Unfortunately the {exam_name} session on {date} at {start_time} ({campus} campus) has been cancelled by the department.

Please log in and register for another session.

CSN CIT Department');

-- Demo students and faculty, plus sample sessions, are created by the app
-- the first time it starts (so their passwords are hashed properly).
