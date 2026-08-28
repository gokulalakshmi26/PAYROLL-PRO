-- ============================================================
-- PayrollPro â€” Complete PostgreSQL Schema
-- Run against database: payrollpro  as user: payroll_app
-- ============================================================

-- 1. users
CREATE TABLE IF NOT EXISTS users (
    id               SERIAL PRIMARY KEY,
    username         TEXT UNIQUE NOT NULL,
    password         TEXT NOT NULL,
    role             TEXT NOT NULL CHECK (role IN ('ADMIN','HR','VIEWER')),
    is_verified      INTEGER NOT NULL DEFAULT 1,
    name             TEXT DEFAULT '',
    must_change_pass BOOLEAN DEFAULT FALSE,
    created_at       TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    last_login       TIMESTAMP WITH TIME ZONE
);
CREATE INDEX IF NOT EXISTS idx_users_username ON users(username);
CREATE INDEX IF NOT EXISTS idx_users_role     ON users(role);

-- 2. login_history
CREATE TABLE IF NOT EXISTS login_history (
    id         SERIAL PRIMARY KEY,
    user_id    INTEGER REFERENCES users(id) ON DELETE SET NULL,
    username   TEXT NOT NULL DEFAULT '',
    role       TEXT NOT NULL DEFAULT '',
    login_at   TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    ip_address TEXT
);
CREATE INDEX IF NOT EXISTS idx_login_user_id ON login_history(user_id);
CREATE INDEX IF NOT EXISTS idx_login_at      ON login_history(login_at DESC);

-- 3. organization_settings
CREATE TABLE IF NOT EXISTS organization_settings (
    id               SERIAL PRIMARY KEY,
    org_name         TEXT DEFAULT 'My Company',
    org_logo         TEXT DEFAULT '',
    org_plan         TEXT DEFAULT 'Enterprise',
    org_address      TEXT DEFAULT '',
    org_state        TEXT DEFAULT '',
    org_location     TEXT DEFAULT '',
    payroll_month    INTEGER,
    payroll_year     INTEGER,
    master_file_path TEXT,
    updated_at       TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);
INSERT INTO organization_settings (id, org_name, payroll_month, payroll_year)
SELECT 1, 'My Company',
       EXTRACT(MONTH FROM NOW())::INTEGER,
       EXTRACT(YEAR  FROM NOW())::INTEGER
WHERE NOT EXISTS (SELECT 1 FROM organization_settings WHERE id = 1);

-- 4. payroll_jobs
CREATE TABLE IF NOT EXISTS payroll_jobs (
    id            SERIAL PRIMARY KEY,
    status        TEXT NOT NULL DEFAULT 'PENDING'
                       CHECK (status IN ('PENDING','IN_PROGRESS','COMPLETED','FAILED')),
    created_at    TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    started_at    TIMESTAMP WITH TIME ZONE,
    completed_at  TIMESTAMP WITH TIME ZONE,
    user_id       INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    parameters    TEXT,
    input_files   TEXT,
    output_file   TEXT,
    error_message TEXT,
    preview_data  TEXT
);
CREATE INDEX IF NOT EXISTS idx_jobs_user_id  ON payroll_jobs(user_id);
CREATE INDEX IF NOT EXISTS idx_jobs_status   ON payroll_jobs(status);
CREATE INDEX IF NOT EXISTS idx_jobs_created  ON payroll_jobs(created_at DESC);

-- 5. employee_payroll_records
CREATE TABLE IF NOT EXISTS employee_payroll_records (
    id                  SERIAL PRIMARY KEY,
    job_id              INTEGER NOT NULL REFERENCES payroll_jobs(id) ON DELETE CASCADE,
    employee_id         TEXT NOT NULL,
    employee_name       TEXT,
    current_designation TEXT,
    new_designation     TEXT,
    old_ctc             NUMERIC(14,2),
    final_ctc           NUMERIC(14,2),
    basic_salary        NUMERIC(14,2),
    gross_amount        NUMERIC(14,2),
    net_salary          NUMERIC(14,2),
    lop_days            NUMERIC(6,2),
    lop_amount          NUMERIC(14,2),
    pf_amount           NUMERIC(14,2),
    ot_pay              NUMERIC(14,2),
    sales_commission    NUMERIC(14,2),
    vpf_amount          NUMERIC(14,2),
    other_deductions    NUMERIC(14,2),
    payroll_status      TEXT DEFAULT 'Processed',
    record_status       TEXT DEFAULT 'original'
);
CREATE INDEX IF NOT EXISTS idx_epr_job_id   ON employee_payroll_records(job_id);
CREATE INDEX IF NOT EXISTS idx_epr_emp_id   ON employee_payroll_records(employee_id);

-- 6. audit_log  (module_10)
CREATE TABLE IF NOT EXISTS audit_log (
    id          SERIAL PRIMARY KEY,
    user_id     INTEGER REFERENCES users(id) ON DELETE SET NULL,
    username    TEXT NOT NULL DEFAULT '',
    action      TEXT NOT NULL,
    target      TEXT,
    detail      TEXT,
    ip_address  TEXT,
    created_at  TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_audit_user_id  ON audit_log(user_id);
CREATE INDEX IF NOT EXISTS idx_audit_action   ON audit_log(action);
CREATE INDEX IF NOT EXISTS idx_audit_created  ON audit_log(created_at DESC);

-- 7. separation_jobs  (module_11)
CREATE TABLE IF NOT EXISTS separation_jobs (
    id                       SERIAL PRIMARY KEY,
    status                   TEXT NOT NULL DEFAULT 'PENDING'
                                  CHECK (status IN ('PENDING','IN_PROGRESS','COMPLETED','FAILED')),
    created_at               TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    completed_at             TIMESTAMP WITH TIME ZONE,
    user_id                  INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    processed_count          INTEGER DEFAULT 0,
    skipped_count            INTEGER DEFAULT 0,
    settlement_file          TEXT,
    updated_master_file      TEXT,
    updated_attendance_file  TEXT,
    updated_monthly_file     TEXT,
    issues_json              TEXT,
    error_message            TEXT,
    run_dir                  TEXT
);
CREATE INDEX IF NOT EXISTS idx_sep_user_id  ON separation_jobs(user_id);
CREATE INDEX IF NOT EXISTS idx_sep_status   ON separation_jobs(status);
CREATE INDEX IF NOT EXISTS idx_sep_created  ON separation_jobs(created_at DESC);

-- 8. separation_records
CREATE TABLE IF NOT EXISTS separation_records (
    id                     SERIAL PRIMARY KEY,
    job_id                 INTEGER NOT NULL REFERENCES separation_jobs(id) ON DELETE CASCADE,
    employee_id            TEXT NOT NULL,
    employee_name          TEXT,
    date_of_exit           DATE,
    reason                 TEXT,
    total_days             INTEGER,
    worked_days            NUMERIC(6,2),
    lop_days_applied       NUMERIC(6,2),
    basic_pay              NUMERIC(14,2),
    dearness_allowance     NUMERIC(14,2),
    other_allowance        NUMERIC(14,2),
    lta                    NUMERIC(14,2),
    leave_encashment       NUMERIC(14,2),
    daily_allowance        NUMERIC(14,2),
    inclusion_total        NUMERIC(14,2),
    statutory_bonus        NUMERIC(14,2),
    house_accommodation    NUMERIC(14,2),
    employer_pf            NUMERIC(14,2),
    conveyance_allowance   NUMERIC(14,2),
    special_expense        NUMERIC(14,2),
    hra                    NUMERIC(14,2),
    award_settlement       NUMERIC(14,2),
    overtime               NUMERIC(14,2),
    commission             NUMERIC(14,2),
    gratuity               NUMERIC(14,2),
    retrenchment_exgratia  NUMERIC(14,2),
    exclusion_total        NUMERIC(14,2),
    gross                  NUMERIC(14,2),
    net_salary             NUMERIC(14,2)
);
CREATE INDEX IF NOT EXISTS idx_seprec_job_id  ON separation_records(job_id);
CREATE INDEX IF NOT EXISTS idx_seprec_emp_id  ON separation_records(employee_id);

