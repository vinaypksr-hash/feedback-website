from flask import Flask, jsonify, redirect, render_template, request, session, url_for
import importlib
import json
import os
from datetime import datetime

try:
    from openpyxl import Workbook, load_workbook
    EXCEL_EXPORT_AVAILABLE = True
except ImportError:
    Workbook = None
    load_workbook = None
    EXCEL_EXPORT_AVAILABLE = False

try:
    psycopg = importlib.import_module("psycopg")
    dict_row = importlib.import_module("psycopg.rows").dict_row
    POSTGRES_AVAILABLE = True
except ImportError:
    psycopg = None
    dict_row = None
    POSTGRES_AVAILABLE = False

APP_DIR = os.path.dirname(__file__)
SUB_FILE = os.path.join(APP_DIR, "submissions.json")
ADMIN_FILE = os.path.join(APP_DIR, "admin_credentials.json")
STUDENT_FILE = os.path.join(APP_DIR, "student_accounts.json")
DESKTOP_DIR = os.path.join(os.path.expanduser("~"), "Desktop")
EXCEL_FILE = os.path.join(DESKTOP_DIR, "college_feedback_submissions.xlsx")
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
VERCEL_ENV = os.environ.get("VERCEL", "").strip()
ADMIN_EMAIL = os.environ.get("ADMIN_EMAIL", "admin@kristujayanti.com")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "Admin@123")
MAX_SUBMISSIONS_PER_STUDENT = 3
TABLE_NAME = "college_feedback_submissions"
ADMIN_TABLE_NAME = "feedback_admin_credentials"
STUDENT_TABLE_NAME = "feedback_student_accounts"

PROGRAMS = {
    "BCA": [
        "Prof. Rakesh Sharma",
        "Dr. Pooja Mehta",
        "Prof. Vivek Singh",
        "Ms. Anjali Verma",
    ],
    "BBA": [
        "Dr. Neha Kapoor",
        "Prof. Rohan Sethi",
        "Ms. Simran Arora",
        "Mr. Arpit Jain",
    ],
    "BED": [
        "Dr. Kavita Yadav",
        "Prof. Meenakshi Rao",
        "Mr. Sandeep Kumar",
        "Ms. Ritu Malhotra",
    ],
}

STUDENT_ACCOUNTS = {
    "25bcyb0152@kristujayanti.com": {
        "name": "Aarav Sharma",
        "password": "aarav@25",
        "rollNumber": "25BCYB0152",
        "program": "BCA",
    },
    "25bcyb0252@kristujayanti.com": {
        "name": "Vihaan Reddy",
        "password": "vihaan@25",
        "rollNumber": "25BCYB0252",
        "program": "BCA",
    },
    "25bcyb0352@kristujayanti.com": {
        "name": "Arjun Nair",
        "password": "arjun@25",
        "rollNumber": "25BCYB0352",
        "program": "BCA",
    },
    "25bcyb0452@kristujayanti.com": {
        "name": "Aditya Mehta",
        "password": "aditya@25",
        "rollNumber": "25BCYB0452",
        "program": "BCA",
    },
    "25bcyb0552@kristujayanti.com": {
        "name": "Rohan Gupta",
        "password": "rohan@25",
        "rollNumber": "25BCYB0552",
        "program": "BCA",
    },
    "25bcyb0652@kristujayanti.com": {
        "name": "Karthik Iyer",
        "password": "karthik@25",
        "rollNumber": "25BCYB0652",
        "program": "BCA",
    },
    "25bcyb0752@kristujayanti.com": {
        "name": "Rahul Das",
        "password": "rahul@25",
        "rollNumber": "25BCYB0752",
        "program": "BCA",
    },
    "25bcyb0852@kristujayanti.com": {
        "name": "Neeraj Kumar",
        "password": "neeraj@25",
        "rollNumber": "25BCYB0852",
        "program": "BCA",
    },
    "25bcyb0952@kristujayanti.com": {
        "name": "Siddharth Jain",
        "password": "siddharth@25",
        "rollNumber": "25BCYB0952",
        "program": "BCA",
    },
    "25bcyb1052@kristujayanti.com": {
        "name": "Manav Kapoor",
        "password": "manav@25",
        "rollNumber": "25BCYB1052",
        "program": "BCA",
    },
    "25bcyb1152@kristujayanti.com": {
        "name": "Harsh Patel",
        "password": "harsh@25",
        "rollNumber": "25BCYB1152",
        "program": "BCA",
    },
    "25bcyb1252@kristujayanti.com": {
        "name": "Akash Verma",
        "password": "akash@25",
        "rollNumber": "25BCYB1252",
        "program": "BCA",
    },
    "25bcyb1352@kristujayanti.com": {
        "name": "Dev Malhotra",
        "password": "dev@25",
        "rollNumber": "25BCYB1352",
        "program": "BCA",
    },
    "25bcyb1452@kristujayanti.com": {
        "name": "Yash Singh",
        "password": "yash@25",
        "rollNumber": "25BCYB1452",
        "program": "BCA",
    },
    "25bcyb1552@kristujayanti.com": {
        "name": "Tanmay Kulkarni",
        "password": "tanmay@25",
        "rollNumber": "25BCYB1552",
        "program": "BCA",
    },
    "25bcyb1652@kristujayanti.com": {
        "name": "Varun Chatterjee",
        "password": "varun@25",
        "rollNumber": "25BCYB1652",
        "program": "BCA",
    },
    "25bcyb1752@kristujayanti.com": {
        "name": "Ishaan Bansal",
        "password": "ishaan@25",
        "rollNumber": "25BCYB1752",
        "program": "BCA",
    },
    "25bcyb1852@kristujayanti.com": {
        "name": "Nikhil Arora",
        "password": "nikhil@25",
        "rollNumber": "25BCYB1852",
        "program": "BCA",
    },
    "25bcyb1952@kristujayanti.com": {
        "name": "Ankit Tiwari",
        "password": "ankit@25",
        "rollNumber": "25BCYB1952",
        "program": "BCA",
    },
    "25bcyb2052@kristujayanti.com": {
        "name": "Ritesh Sinha",
        "password": "ritesh@25",
        "rollNumber": "25BCYB2052",
        "program": "BCA",
    },
    "25bba0152@kristujayanti.com": {
        "name": "Sneha Joshi",
        "password": "sneha@25",
        "rollNumber": "25BBA0152",
        "program": "BBA",
    },
    "25bba0252@kristujayanti.com": {
        "name": "Priya Nair",
        "password": "priya@25",
        "rollNumber": "25BBA0252",
        "program": "BBA",
    },
    "25bba0352@kristujayanti.com": {
        "name": "Aditi Sharma",
        "password": "aditi@25",
        "rollNumber": "25BBA0352",
        "program": "BBA",
    },
    "25bba0452@kristujayanti.com": {
        "name": "Kavya Reddy",
        "password": "kavya@25",
        "rollNumber": "25BBA0452",
        "program": "BBA",
    },
    "25bba0552@kristujayanti.com": {
        "name": "Pooja Mehta",
        "password": "pooja@25",
        "rollNumber": "25BBA0552",
        "program": "BBA",
    },
    "25bba0652@kristujayanti.com": {
        "name": "Neha Gupta",
        "password": "neha@25",
        "rollNumber": "25BBA0652",
        "program": "BBA",
    },
    "25bba0752@kristujayanti.com": {
        "name": "Ananya Iyer",
        "password": "ananya@25",
        "rollNumber": "25BBA0752",
        "program": "BBA",
    },
    "25bba0852@kristujayanti.com": {
        "name": "Riya Das",
        "password": "riya@25",
        "rollNumber": "25BBA0852",
        "program": "BBA",
    },
    "25bba0952@kristujayanti.com": {
        "name": "Meera Jain",
        "password": "meera@25",
        "rollNumber": "25BBA0952",
        "program": "BBA",
    },
    "25bba1052@kristujayanti.com": {
        "name": "Shreya Kapoor",
        "password": "shreya@25",
        "rollNumber": "25BBA1052",
        "program": "BBA",
    },
    "25bba1152@kristujayanti.com": {
        "name": "Divya Patel",
        "password": "divya@25",
        "rollNumber": "25BBA1152",
        "program": "BBA",
    },
    "25bba1252@kristujayanti.com": {
        "name": "Ishita Verma",
        "password": "ishita@25",
        "rollNumber": "25BBA1252",
        "program": "BBA",
    },
    "25bba1352@kristujayanti.com": {
        "name": "Nandini Singh",
        "password": "nandini@25",
        "rollNumber": "25BBA1352",
        "program": "BBA",
    },
    "25bba1452@kristujayanti.com": {
        "name": "Komal Kulkarni",
        "password": "komal@25",
        "rollNumber": "25BBA1452",
        "program": "BBA",
    },
    "25bba1552@kristujayanti.com": {
        "name": "Taniya Chatterjee",
        "password": "taniya@25",
        "rollNumber": "25BBA1552",
        "program": "BBA",
    },
    "25bba1652@kristujayanti.com": {
        "name": "Muskan Bansal",
        "password": "muskan@25",
        "rollNumber": "25BBA1652",
        "program": "BBA",
    },
    "25bba1752@kristujayanti.com": {
        "name": "Payal Arora",
        "password": "payal@25",
        "rollNumber": "25BBA1752",
        "program": "BBA",
    },
    "25bba1852@kristujayanti.com": {
        "name": "Ritu Tiwari",
        "password": "ritu@25",
        "rollNumber": "25BBA1852",
        "program": "BBA",
    },
    "25bba1952@kristujayanti.com": {
        "name": "Sakshi Sinha",
        "password": "sakshi@25",
        "rollNumber": "25BBA1952",
        "program": "BBA",
    },
    "25bba2052@kristujayanti.com": {
        "name": "Simran Kaur",
        "password": "simran@25",
        "rollNumber": "25BBA2052",
        "program": "BBA",
    },
    "25bd0152@kristujayanti.com": {
        "name": "Aman Yadav",
        "password": "aman@25",
        "rollNumber": "25BD0152",
        "program": "BED",
    },
    "25bd0252@kristujayanti.com": {
        "name": "Deepak Mishra",
        "password": "deepak@25",
        "rollNumber": "25BD0252",
        "program": "BED",
    },
    "25bd0352@kristujayanti.com": {
        "name": "Rohit Nair",
        "password": "rohit@25",
        "rollNumber": "25BD0352",
        "program": "BED",
    },
    "25bd0452@kristujayanti.com": {
        "name": "Saurabh Mehta",
        "password": "saurabh@25",
        "rollNumber": "25BD0452",
        "program": "BED",
    },
    "25bd0552@kristujayanti.com": {
        "name": "Abhishek Gupta",
        "password": "abhishek@25",
        "rollNumber": "25BD0552",
        "program": "BED",
    },
    "25bd0652@kristujayanti.com": {
        "name": "Naveen Iyer",
        "password": "naveen@25",
        "rollNumber": "25BD0652",
        "program": "BED",
    },
    "25bd0752@kristujayanti.com": {
        "name": "Gaurav Das",
        "password": "gaurav@25",
        "rollNumber": "25BD0752",
        "program": "BED",
    },
    "25bd0852@kristujayanti.com": {
        "name": "Mohit Kumar",
        "password": "mohit@25",
        "rollNumber": "25BD0852",
        "program": "BED",
    },
    "25bd0952@kristujayanti.com": {
        "name": "Pranav Jain",
        "password": "pranav@25",
        "rollNumber": "25BD0952",
        "program": "BED",
    },
    "25bd1052@kristujayanti.com": {
        "name": "Kunal Kapoor",
        "password": "kunal@25",
        "rollNumber": "25BD1052",
        "program": "BED",
    },
    "25bd1152@kristujayanti.com": {
        "name": "Tarun Patel",
        "password": "tarun@25",
        "rollNumber": "25BD1152",
        "program": "BED",
    },
    "25bd1252@kristujayanti.com": {
        "name": "Vivek Verma",
        "password": "vivek@25",
        "rollNumber": "25BD1252",
        "program": "BED",
    },
    "25bd1352@kristujayanti.com": {
        "name": "Raj Singh",
        "password": "raj@25",
        "rollNumber": "25BD1352",
        "program": "BED",
    },
    "25bd1452@kristujayanti.com": {
        "name": "Shubham Kulkarni",
        "password": "shubham@25",
        "rollNumber": "25BD1452",
        "program": "BED",
    },
    "25bd1552@kristujayanti.com": {
        "name": "Ajay Chatterjee",
        "password": "ajay@25",
        "rollNumber": "25BD1552",
        "program": "BED",
    },
    "25bd1652@kristujayanti.com": {
        "name": "Sandeep Bansal",
        "password": "sandeep@25",
        "rollNumber": "25BD1652",
        "program": "BED",
    },
    "25bd1752@kristujayanti.com": {
        "name": "Lokesh Arora",
        "password": "lokesh@25",
        "rollNumber": "25BD1752",
        "program": "BED",
    },
    "25bd1852@kristujayanti.com": {
        "name": "Manish Tiwari",
        "password": "manish@25",
        "rollNumber": "25BD1852",
        "program": "BED",
    },
    "25bd1952@kristujayanti.com": {
        "name": "Pankaj Sinha",
        "password": "pankaj@25",
        "rollNumber": "25BD1952",
        "program": "BED",
    },
    "25bd2052@kristujayanti.com": {
        "name": "Vikas Chauhan",
        "password": "vikas@25",
        "rollNumber": "25BD2052",
        "program": "BED",
    },
}

EXCEL_HEADERS = [
    "studentName",
    "studentEmail",
    "rollNumber",
    "program",
    "faculty",
    "teachingRating",
    "behaviourRating",
    "recommendation",
    "comments",
    "receivedAt",
]

app = Flask(__name__, static_folder="static", template_folder="templates")
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "change-this-secret-key")


def normalize_identity(value):
    return (value or "").strip().lower()


def ensure_student_file():
    if not os.path.exists(STUDENT_FILE):
        with open(STUDENT_FILE, "w", encoding="utf-8") as handle:
            json.dump({}, handle, indent=2)


def load_saved_student_accounts():
    ensure_student_file()
    try:
        with open(STUDENT_FILE, "r", encoding="utf-8") as handle:
            data = json.load(handle)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def get_all_student_accounts():
    if use_postgres():
        return get_postgres_student_accounts()
    accounts = dict(STUDENT_ACCOUNTS)
    accounts.update(load_saved_student_accounts())
    return accounts


def get_student_account(email):
    return get_all_student_accounts().get(normalize_identity(email))


def infer_program_from_email(email):
    local_part = normalize_identity(email).split("@")[0]
    if "bcyb" in local_part:
        return "BCA"
    if "bba" in local_part:
        return "BBA"
    if local_part.startswith("25bd") or "bed" in local_part or "bd" in local_part:
        return "BED"
    return "BCA"


def build_student_account(name, email, password):
    normalized_email = normalize_identity(email)
    return {
        "name": name.strip(),
        "password": password,
        "rollNumber": normalized_email.split("@")[0].upper(),
        "program": infer_program_from_email(normalized_email),
    }


def get_default_student_accounts():
    return {email: dict(account) for email, account in STUDENT_ACCOUNTS.items()}


def get_postgres_admin_credentials():
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT email, password
                FROM {ADMIN_TABLE_NAME}
                WHERE is_active = TRUE
                ORDER BY updated_at DESC
                LIMIT 1
                """
            )
            row = cur.fetchone()
            if row:
                return {"email": row["email"], "password": row["password"]}
    return {"email": ADMIN_EMAIL, "password": ADMIN_PASSWORD}


def save_postgres_admin_credentials(email, password):
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(f"UPDATE {ADMIN_TABLE_NAME} SET is_active = FALSE")
            cur.execute(
                f"""
                INSERT INTO {ADMIN_TABLE_NAME} (email, password, is_active, updated_at)
                VALUES (%s, %s, TRUE, NOW())
                """,
                (email, password),
            )
        conn.commit()


def get_postgres_student_accounts():
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT
                    student_name AS "name",
                    student_email AS "email",
                    student_password AS "password",
                    roll_number AS "rollNumber",
                    program
                FROM {STUDENT_TABLE_NAME}
                ORDER BY student_email ASC
                """
            )
            rows = cur.fetchall()
    return {
        normalize_identity(row["email"]): {
            "name": row["name"],
            "password": row["password"],
            "rollNumber": row["rollNumber"],
            "program": row["program"],
        }
        for row in rows
    }


def save_postgres_student_account(name, email, password):
    account = build_student_account(name, email, password)
    normalized_email = normalize_identity(email)
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                INSERT INTO {STUDENT_TABLE_NAME} (
                    student_name,
                    student_email,
                    student_password,
                    roll_number,
                    program,
                    created_at
                )
                VALUES (%s, %s, %s, %s, %s, NOW())
                ON CONFLICT (student_email)
                DO UPDATE SET
                    student_name = EXCLUDED.student_name,
                    student_password = EXCLUDED.student_password,
                    roll_number = EXCLUDED.roll_number,
                    program = EXCLUDED.program
                """,
                (
                    account["name"],
                    normalized_email,
                    account["password"],
                    account["rollNumber"],
                    account["program"],
                ),
            )
        conn.commit()


def seed_postgres_auth_tables():
    student_accounts = get_default_student_accounts()
    if not VERCEL_ENV:
        student_accounts.update(load_saved_student_accounts())

    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(f"SELECT COUNT(*) AS total FROM {ADMIN_TABLE_NAME}")
            admin_total = cur.fetchone()["total"]
            if admin_total == 0:
                cur.execute(
                    f"""
                    INSERT INTO {ADMIN_TABLE_NAME} (email, password, is_active, updated_at)
                    VALUES (%s, %s, TRUE, NOW())
                    """,
                    (ADMIN_EMAIL, ADMIN_PASSWORD),
                )

            for email, account in student_accounts.items():
                cur.execute(
                    f"""
                    INSERT INTO {STUDENT_TABLE_NAME} (
                        student_name,
                        student_email,
                        student_password,
                        roll_number,
                        program,
                        created_at
                    )
                    VALUES (%s, %s, %s, %s, %s, NOW())
                    ON CONFLICT (student_email) DO NOTHING
                    """,
                    (
                        account["name"],
                        normalize_identity(email),
                        account["password"],
                        account["rollNumber"],
                        account["program"],
                    ),
                )
        conn.commit()


def save_student_account(name, email, password):
    if use_postgres():
        save_postgres_student_account(name, email, password)
        return
    accounts = load_saved_student_accounts()
    normalized_email = normalize_identity(email)
    accounts[normalized_email] = build_student_account(name, email, password)
    with open(STUDENT_FILE, "w", encoding="utf-8") as handle:
        json.dump(accounts, handle, indent=2)


def get_admin_student_accounts():
    if use_postgres():
        accounts = get_postgres_student_accounts()
    else:
        accounts = get_all_student_accounts()
    return [
        {
            "name": account["name"],
            "email": email,
            "rollNumber": account["rollNumber"],
            "program": account["program"],
        }
        for email, account in sorted(accounts.items())
    ]


def use_postgres():
    return bool(DATABASE_URL and POSTGRES_AVAILABLE)


def should_use_excel_export():
    return EXCEL_EXPORT_AVAILABLE and not VERCEL_ENV


def get_db_connection():
    if not use_postgres():
        return None
    return psycopg.connect(DATABASE_URL, row_factory=dict_row)


def get_storage_health():
    if use_postgres():
        try:
            ensure_database()
            with get_db_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("SELECT 1 AS ok")
                    row = cur.fetchone()
            return {
                "ok": bool(row and row["ok"] == 1),
                "storage": "postgres",
                "databaseConfigured": True,
                "postgresDriverAvailable": POSTGRES_AVAILABLE,
                "table": TABLE_NAME,
            }
        except Exception as exc:
            return {
                "ok": False,
                "storage": "postgres",
                "databaseConfigured": True,
                "postgresDriverAvailable": POSTGRES_AVAILABLE,
                "table": TABLE_NAME,
                "error": str(exc),
            }

    try:
        ensure_submissions_file()
        return {
            "ok": True,
            "storage": "json",
            "databaseConfigured": bool(DATABASE_URL),
            "postgresDriverAvailable": POSTGRES_AVAILABLE,
            "file": SUB_FILE,
        }
    except Exception as exc:
        return {
            "ok": False,
            "storage": "json",
            "databaseConfigured": bool(DATABASE_URL),
            "postgresDriverAvailable": POSTGRES_AVAILABLE,
            "file": SUB_FILE,
            "error": str(exc),
        }


def ensure_database():
    if not use_postgres():
        return

    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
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
                )
                """
            )
            cur.execute(
                f"""
                CREATE TABLE IF NOT EXISTS {ADMIN_TABLE_NAME} (
                    id BIGSERIAL PRIMARY KEY,
                    email TEXT NOT NULL,
                    password TEXT NOT NULL,
                    is_active BOOLEAN NOT NULL DEFAULT TRUE,
                    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                f"""
                CREATE TABLE IF NOT EXISTS {STUDENT_TABLE_NAME} (
                    id BIGSERIAL PRIMARY KEY,
                    student_name TEXT NOT NULL,
                    student_email TEXT NOT NULL UNIQUE,
                    student_password TEXT NOT NULL,
                    roll_number TEXT NOT NULL,
                    program TEXT NOT NULL,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
        conn.commit()
    seed_postgres_auth_tables()


def ensure_submissions_file():
    if not os.path.exists(SUB_FILE):
        with open(SUB_FILE, "w", encoding="utf-8") as handle:
            json.dump([], handle)


def ensure_admin_file():
    if not os.path.exists(ADMIN_FILE):
        with open(ADMIN_FILE, "w", encoding="utf-8") as handle:
            json.dump(
                {
                    "email": ADMIN_EMAIL,
                    "password": ADMIN_PASSWORD,
                },
                handle,
                indent=2,
            )


def load_admin_credentials():
    if use_postgres():
        return get_postgres_admin_credentials()
    ensure_admin_file()
    try:
        with open(ADMIN_FILE, "r", encoding="utf-8") as handle:
            data = json.load(handle)
            return {
                "email": (data.get("email") or ADMIN_EMAIL).strip(),
                "password": data.get("password") or ADMIN_PASSWORD,
            }
    except Exception:
        return {"email": ADMIN_EMAIL, "password": ADMIN_PASSWORD}


def save_admin_credentials(email, password):
    if use_postgres():
        save_postgres_admin_credentials(email, password)
        return
    with open(ADMIN_FILE, "w", encoding="utf-8") as handle:
        json.dump({"email": email, "password": password}, handle, indent=2)


def load_file_submissions():
    ensure_submissions_file()
    try:
        with open(SUB_FILE, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:
        return []


def save_file_submission(entry):
    submissions = load_file_submissions()
    submissions.append(entry)
    with open(SUB_FILE, "w", encoding="utf-8") as handle:
        json.dump(submissions, handle, indent=2, ensure_ascii=False)


def normalize_submission_entry(entry):
    if not isinstance(entry, dict):
        return {}

    teacher_comments = entry.get("teacherComments") or {}
    combined_comments = (entry.get("comments") or "").strip()
    if not combined_comments and teacher_comments:
        combined_comments = " | ".join(
            f"{teacher}: {comment}".strip()
            for teacher, comment in teacher_comments.items()
            if (comment or "").strip()
        )

    faculty_value = entry.get("faculty") or ""
    if not faculty_value:
        teachers = entry.get("teachers") or []
        if isinstance(teachers, list):
            faculty_value = ", ".join(teacher for teacher in teachers if teacher)
        elif teachers:
            faculty_value = str(teachers)
        else:
            faculty_value = entry.get("course") or ""

    recommendation = entry.get("recommendation") or ""
    if not recommendation and "consent" in entry:
        recommendation = "Yes" if entry.get("consent") else "No"

    teaching_rating = entry.get("teachingRating")
    if teaching_rating in (None, ""):
        teaching_rating = entry.get("rating", "")

    behaviour_rating = entry.get("behaviourRating")
    if behaviour_rating in (None, ""):
        behaviour_rating = entry.get("rating", "")

    return {
        "studentName": entry.get("studentName") or entry.get("name") or "",
        "studentEmail": entry.get("studentEmail") or entry.get("email") or "",
        "rollNumber": entry.get("rollNumber") or "",
        "program": entry.get("program") or "",
        "faculty": faculty_value,
        "teachingRating": teaching_rating,
        "behaviourRating": behaviour_rating,
        "recommendation": recommendation,
        "comments": combined_comments,
        "receivedAt": entry.get("receivedAt") or "",
    }


def get_postgres_submissions():
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT
                    student_name AS "studentName",
                    student_email AS "studentEmail",
                    roll_number AS "rollNumber",
                    program,
                    faculty,
                    teaching_rating AS "teachingRating",
                    behaviour_rating AS "behaviourRating",
                    recommendation,
                    comments,
                    to_char(received_at AT TIME ZONE 'UTC', 'YYYY-MM-DD\"T\"HH24:MI:SS.MS\"Z\"') AS "receivedAt"
                FROM {TABLE_NAME}
                ORDER BY received_at DESC
                """
            )
            return cur.fetchall()


def count_postgres_submissions(student_email, roll_number):
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT COUNT(*) AS total
                FROM {TABLE_NAME}
                WHERE lower(trim(student_email)) = %s
                  AND lower(trim(roll_number)) = %s
                """,
                (normalize_identity(student_email), normalize_identity(roll_number)),
            )
            row = cur.fetchone()
            return row["total"] if row else 0


def save_postgres_submission(entry):
    ensure_database()
    with get_db_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                INSERT INTO {TABLE_NAME} (
                    student_name,
                    student_email,
                    roll_number,
                    program,
                    faculty,
                    teaching_rating,
                    behaviour_rating,
                    recommendation,
                    comments,
                    received_at
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    entry.get("studentName", ""),
                    entry.get("studentEmail", ""),
                    entry.get("rollNumber", ""),
                    entry.get("program", ""),
                    entry.get("faculty", ""),
                    int(entry.get("teachingRating", 0)),
                    int(entry.get("behaviourRating", 0)),
                    entry.get("recommendation", ""),
                    entry.get("comments", ""),
                    entry.get("receivedAt"),
                ),
            )
        conn.commit()


def count_matching_submissions(entries, student_email, roll_number):
    normalized_email = normalize_identity(student_email)
    normalized_roll = normalize_identity(roll_number)
    return sum(
        1
        for entry in entries
        if normalize_identity(entry.get("studentEmail") or entry.get("email")) == normalized_email
        and normalize_identity(entry.get("rollNumber")) == normalized_roll
    )


def get_submission_count(student_email, roll_number):
    if use_postgres():
        return count_postgres_submissions(student_email, roll_number)
    return count_matching_submissions(load_file_submissions(), student_email, roll_number)


def get_all_submissions():
    if use_postgres():
        submissions = get_postgres_submissions()
    else:
        submissions = load_file_submissions()

    normalized = [normalize_submission_entry(item) for item in submissions]
    return sorted(normalized, key=lambda item: item.get("receivedAt", ""), reverse=True)


def save_submission(entry):
    if use_postgres():
        save_postgres_submission(entry)
        return
    save_file_submission(entry)


def ensure_excel_file():
    if not should_use_excel_export():
        return

    os.makedirs(DESKTOP_DIR, exist_ok=True)
    if os.path.exists(EXCEL_FILE):
        return

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Feedback"
    sheet.append(EXCEL_HEADERS)
    for entry in get_all_submissions():
        sheet.append([entry.get(header, "") for header in EXCEL_HEADERS])
    workbook.save(EXCEL_FILE)


def append_submission_to_excel(entry):
    if not should_use_excel_export():
        return

    ensure_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active
    sheet.append([entry.get(header, "") for header in EXCEL_HEADERS])
    workbook.save(EXCEL_FILE)


def get_student_session():
    return session.get("student")


def student_is_logged_in():
    return bool(get_student_session())


def admin_is_logged_in():
    return bool(session.get("admin"))


def build_student_feedback_entry(data):
    student = get_student_session()
    return {
        "studentName": student["studentName"],
        "studentEmail": student["studentEmail"],
        "rollNumber": student["rollNumber"],
        "program": student["program"],
        "faculty": data.get("faculty", "").strip(),
        "teachingRating": int(data.get("teachingRating", 0)),
        "behaviourRating": int(data.get("behaviourRating", 0)),
        "recommendation": data.get("recommendation", "").strip(),
        "comments": data.get("comments", "").strip(),
        "receivedAt": datetime.utcnow().isoformat() + "Z",
    }


@app.route("/")
def home():
    return render_template(
        "home.html",
        student=get_student_session(),
        admin_logged_in=admin_is_logged_in(),
    )


@app.route("/student/login", methods=["GET", "POST"])
@app.route("/login", methods=["GET", "POST"])
def student_login():
    if request.method == "GET" and student_is_logged_in():
        return redirect(url_for("feedback"))

    if request.method == "POST":
        student_email = (request.form.get("studentEmail") or "").strip()
        student_password = request.form.get("studentPassword") or ""

        if not student_email or not student_password:
            return render_template(
                "login.html",
                error="Please enter your email ID and password correctly.",
            )

        account = get_student_account(student_email)

        if not account:
            return render_template(
                "login.html",
                error="Student account not found for this email ID.",
            )

        if account["password"] != student_password:
            return render_template(
                "login.html",
                error="Invalid student email ID or password.",
            )

        session["student"] = {
            "studentName": account["name"],
            "studentEmail": normalize_identity(student_email),
            "rollNumber": account["rollNumber"],
            "program": account["program"],
        }
        return redirect(url_for("feedback"))

    return render_template("login.html", error=None)


@app.route("/logout")
def logout():
    session.pop("student", None)
    return redirect(url_for("student_login"))


@app.route("/student")
@app.route("/feedback")
def feedback():
    student = get_student_session()
    if not student:
        return redirect(url_for("student_login"))

    return render_template(
        "index.html",
        student=student,
        faculties=PROGRAMS[student["program"]],
    )


@app.route("/submit", methods=["POST"])
def submit():
    student = get_student_session()
    if not student:
        return jsonify({"error": "Please login as a student first."}), 401

    data = request.get_json() or {}
    faculty = (data.get("faculty") or "").strip()
    recommendation = (data.get("recommendation") or "").strip()

    if faculty not in PROGRAMS.get(student["program"], []):
        return jsonify({"error": "Please choose a valid faculty member."}), 400

    try:
        teaching_rating = int(data.get("teachingRating", 0))
        behaviour_rating = int(data.get("behaviourRating", 0))
    except (TypeError, ValueError):
        return jsonify({"error": "Ratings must be valid numbers."}), 400

    if teaching_rating not in range(1, 6) or behaviour_rating not in range(1, 6):
        return jsonify({"error": "Ratings must be between 1 and 5."}), 400

    if recommendation not in {"Yes", "No", "Maybe"}:
        return jsonify({"error": "Please choose a recommendation option."}), 400

    if get_submission_count(student["studentEmail"], student["rollNumber"]) >= MAX_SUBMISSIONS_PER_STUDENT:
        return jsonify({"error": "This student account has reached the submission limit."}), 400

    entry = build_student_feedback_entry(data)
    save_submission(entry)

    try:
        append_submission_to_excel(entry)
    except Exception as exc:
        print(f"Excel export skipped: {exc}")

    return jsonify({"ok": True})


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip()
        password = request.form.get("password") or ""
        credentials = load_admin_credentials()

        if email == credentials["email"] and password == credentials["password"]:
            session["admin"] = {"email": email}
            return redirect(url_for("admin_dashboard"))

        return render_template("admin_login.html", error="Invalid admin email or password.")

    return render_template("admin_login.html", error=None)


@app.route("/admin/logout")
def admin_logout():
    session.pop("admin", None)
    return redirect(url_for("admin_login"))


@app.route("/admin")
def admin_dashboard():
    if not admin_is_logged_in():
        return redirect(url_for("admin_login"))

    return render_template(
        "admin.html",
        programs=PROGRAMS.keys(),
        admin_credentials=load_admin_credentials(),
        student_accounts=get_admin_student_accounts(),
    )


@app.route("/api/admin/credentials", methods=["POST"])
def update_admin_credentials():
    if not admin_is_logged_in():
        return jsonify({"error": "Unauthorized"}), 401

    data = request.get_json() or {}
    email = (data.get("email") or "").strip()
    password = data.get("password") or ""

    if not email or "@" not in email:
        return jsonify({"error": "Please provide a valid admin email."}), 400

    if len(password) < 4:
        return jsonify({"error": "Password must be at least 4 characters long."}), 400

    save_admin_credentials(email, password)
    session["admin"] = {"email": email}
    return jsonify({"ok": True, "email": email})


@app.route("/api/admin/students", methods=["GET", "POST"])
def manage_student_accounts():
    if not admin_is_logged_in():
        return jsonify({"error": "Unauthorized"}), 401

    if request.method == "GET":
        return jsonify(get_admin_student_accounts())

    data = request.get_json() or {}
    name = (data.get("name") or "").strip()
    email = (data.get("email") or "").strip()
    password = data.get("password") or ""

    if not name or not email or not password:
        return jsonify({"error": "Please enter student name, email ID, and password."}), 400

    if "@" not in email:
        return jsonify({"error": "Please enter a valid student email ID."}), 400

    if len(password) < 4:
        return jsonify({"error": "Student password must be at least 4 characters long."}), 400

    if get_student_account(email):
        return jsonify({"error": "A student login already exists for this email ID."}), 400

    save_student_account(name, email, password)
    account = get_student_account(email)
    return jsonify(
        {
            "ok": True,
            "student": {
                "name": account["name"],
                "email": normalize_identity(email),
                "rollNumber": account["rollNumber"],
                "program": account["program"],
            },
        }
    )


@app.route("/api/admin/submissions")
def admin_submissions():
    if not admin_is_logged_in():
        return jsonify({"error": "Unauthorized"}), 401

    submissions = get_all_submissions()
    program = (request.args.get("program") or "").strip().upper()

    if program:
        submissions = [item for item in submissions if (item.get("program") or "").upper() == program]

    return jsonify(submissions)


@app.route("/api/health", methods=["GET"])
def health():
    health_data = get_storage_health()
    health_data["status"] = "healthy" if health_data["ok"] else "unhealthy"
    return jsonify(health_data), (200 if health_data["ok"] else 503)


if __name__ == "__main__":
    if use_postgres():
        ensure_database()
    else:
        ensure_submissions_file()

    try:
        ensure_excel_file()
    except Exception as exc:
        print(f"Excel setup skipped: {exc}")

    app.run(host="127.0.0.1", port=5000, debug=True, use_reloader=False)
