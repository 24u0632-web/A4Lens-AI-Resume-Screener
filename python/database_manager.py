import sqlite3
import csv
from pathlib import Path
from datetime import datetime

BASE_DIR = Path(__file__).resolve().parent.parent
DB_FOLDER = BASE_DIR / "database"
DB_PATH = DB_FOLDER / "recruitment.db"
CSV_PATH = BASE_DIR / "output" / "screening_results.csv"

DB_FOLDER.mkdir(parents=True, exist_ok=True)

if not CSV_PATH.exists():
    raise FileNotFoundError(f"CSV file not found: {CSV_PATH}")

connection = sqlite3.connect(DB_PATH)
cursor = connection.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS candidates (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    email TEXT UNIQUE,
    phone TEXT,
    matched_skills TEXT,
    missing_skills TEXT,
    match_score REAL,
    screening_status TEXT,
    job_title TEXT,
    screened_at TEXT
)
""")

with open(CSV_PATH, "r", encoding="utf-8-sig", newline="") as file:
    reader = csv.DictReader(file)
    for row in reader:
        score = float(row["Skill Match Score"])

        if score >= 70:
            status = "Strong Match"
        elif score >= 40:
            status = "Partial Match"
        else:
            status = "Low Match"

        email_val = (row["Email"] or "").strip()
        if not email_val or email_val.lower() == "not found":
            # Avoid overwriting multiple candidates who lack an email
            email_val = f"no-email-{row['Name'].strip().lower().replace(' ', '-')}@local"

        cursor.execute("""
        INSERT INTO candidates (
            name, email, phone, matched_skills,
            missing_skills, match_score,
            screening_status, job_title, screened_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(email) DO UPDATE SET
            name = excluded.name,
            phone = excluded.phone,
            matched_skills = excluded.matched_skills,
            missing_skills = excluded.missing_skills,
            match_score = excluded.match_score,
            screening_status = excluded.screening_status,
            job_title = excluded.job_title,
            screened_at = excluded.screened_at
        """, (
            row["Name"],
            email_val,
            row["Phone"],
            row["Matched Skills"],
            row["Missing Skills"],
            score,
            status,
            "Python Developer",
            datetime.now().isoformat(timespec="seconds")
        ))

connection.commit()

print("\nDATABASE RECORDS")
print("================")
cursor.execute("""
SELECT name, email, phone, match_score, screening_status
FROM candidates
ORDER BY match_score DESC
""")
for candidate in cursor.fetchall():
    print(candidate)

connection.close()
print("\nDatabase updated successfully!")
print("Location:", DB_PATH)
