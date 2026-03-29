-- PostgreSQL setup for the feedback website.
-- Safe to run multiple times.
-- This script keeps already added data by:
-- 1. never dropping tables
-- 2. using CREATE TABLE IF NOT EXISTS
-- 3. using ALTER TABLE ... ADD COLUMN IF NOT EXISTS for upgrades

BEGIN;

CREATE TABLE IF NOT EXISTS college_feedback_submissions (
    id BIGSERIAL PRIMARY KEY,
    student_name TEXT NOT NULL,
    student_email TEXT NOT NULL,
    roll_number TEXT NOT NULL,
    program TEXT NOT NULL,
    faculty TEXT NOT NULL,
    teaching_rating INTEGER NOT NULL,
    behaviour_rating INTEGER NOT NULL,
    recommendation TEXT NOT NULL,
    comments TEXT,
    received_at TIMESTAMPTZ NOT NULL
);

CREATE TABLE IF NOT EXISTS feedback_admin_credentials (
    id BIGSERIAL PRIMARY KEY,
    email TEXT NOT NULL,
    password TEXT NOT NULL,
    is_active BOOLEAN NOT NULL DEFAULT TRUE,
    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS feedback_student_accounts (
    id BIGSERIAL PRIMARY KEY,
    student_name TEXT NOT NULL,
    student_email TEXT NOT NULL UNIQUE,
    student_password TEXT NOT NULL,
    roll_number TEXT NOT NULL,
    program TEXT NOT NULL,
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

ALTER TABLE college_feedback_submissions
    ADD COLUMN IF NOT EXISTS student_name TEXT,
    ADD COLUMN IF NOT EXISTS student_email TEXT,
    ADD COLUMN IF NOT EXISTS roll_number TEXT,
    ADD COLUMN IF NOT EXISTS program TEXT,
    ADD COLUMN IF NOT EXISTS faculty TEXT,
    ADD COLUMN IF NOT EXISTS teaching_rating INTEGER,
    ADD COLUMN IF NOT EXISTS behaviour_rating INTEGER,
    ADD COLUMN IF NOT EXISTS recommendation TEXT,
    ADD COLUMN IF NOT EXISTS comments TEXT,
    ADD COLUMN IF NOT EXISTS received_at TIMESTAMPTZ;

ALTER TABLE feedback_admin_credentials
    ADD COLUMN IF NOT EXISTS email TEXT,
    ADD COLUMN IF NOT EXISTS password TEXT,
    ADD COLUMN IF NOT EXISTS is_active BOOLEAN NOT NULL DEFAULT TRUE,
    ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW();

ALTER TABLE feedback_student_accounts
    ADD COLUMN IF NOT EXISTS student_name TEXT,
    ADD COLUMN IF NOT EXISTS student_email TEXT,
    ADD COLUMN IF NOT EXISTS student_password TEXT,
    ADD COLUMN IF NOT EXISTS roll_number TEXT,
    ADD COLUMN IF NOT EXISTS program TEXT,
    ADD COLUMN IF NOT EXISTS created_at TIMESTAMPTZ NOT NULL DEFAULT NOW();

CREATE INDEX IF NOT EXISTS idx_feedback_received_at
    ON college_feedback_submissions (received_at DESC);

CREATE INDEX IF NOT EXISTS idx_feedback_student_lookup
    ON college_feedback_submissions (lower(trim(student_email)), lower(trim(roll_number)));

CREATE INDEX IF NOT EXISTS idx_feedback_program
    ON college_feedback_submissions (program);

CREATE INDEX IF NOT EXISTS idx_feedback_faculty
    ON college_feedback_submissions (faculty);

CREATE INDEX IF NOT EXISTS idx_admin_credentials_active
    ON feedback_admin_credentials (is_active, updated_at DESC);

CREATE INDEX IF NOT EXISTS idx_student_accounts_email
    ON feedback_student_accounts (lower(trim(student_email)));

CREATE INDEX IF NOT EXISTS idx_student_accounts_program
    ON feedback_student_accounts (program);

COMMIT;
