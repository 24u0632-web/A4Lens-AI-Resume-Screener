
import pymupdf
import os
import re

# Skills and their alternative names
SKILL_ALIASES = {
    "Python": ["python"],
    "SQL": ["sql"],
    "Flask": ["flask"],
    "REST APIs": ["rest api", "rest apis"],
    "Git": ["git"],
    "HTML": ["html"],
    "CSS": ["css"],
    "Database Management": [
        "sqlite", "mysql", "postgresql",
        "database management"
    ]
}


def extract_resume_text(pdf_path):

    if not os.path.exists(pdf_path):
        print("Resume not found!")
        return ""

    document = pymupdf.open(pdf_path)
    text = ""

    for page in document:
        text += page.get_text() + "\n"

    document.close()
    return text


def extract_candidate_details(text):

    lines = [line.strip() for line in text.splitlines()
             if line.strip()]

    name = lines[0] if lines else "Not found"

    email = re.search(
        r'[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}', text
    )

    phone = re.search(
        r'\b(?:\+91[-\s]?)?[6-9]\d{9}\b', text
    )

    found_skills = []

    for skill, aliases in SKILL_ALIASES.items():
        for alias in aliases:
            pattern = r'(?<!\w)' + re.escape(alias) + r'(?!\w)'

            if re.search(pattern, text, re.IGNORECASE):
                found_skills.append(skill)
                break

    return {
        "Name": name,
        "Email": email.group() if email else "Not found",
        "Phone": phone.group() if phone else "Not found",
        "Skills": found_skills
    }


def read_job_description(file_path):

    with open(file_path, "r", encoding="utf-8") as file:
        jd_text = file.read()

    match = re.search(
        r'REQUIRED SKILLS:\s*\n?([^\n]+)',
        jd_text,
        re.IGNORECASE
    )

    if not match:
        return []

    return [
        skill.strip().rstrip(".")
        for skill in match.group(1).split(",")
        if skill.strip()
    ]


def match_candidate(candidate_skills, required_skills):

    matched = [
        skill for skill in required_skills
        if skill in candidate_skills
    ]

    missing = [
        skill for skill in required_skills
        if skill not in candidate_skills
    ]

    score = (
        len(matched) / len(required_skills) * 100
        if required_skills else 0
    )

    return matched, missing, score


# MAIN PROGRAM

print("\nAI RESUME SCREENING SYSTEM")
print("--------------------------")

pdf_path = input("Enter resume PDF path: ")

jd_path = "job_description/python_developer.txt"

resume_text = extract_resume_text(pdf_path)

if resume_text:

    candidate = extract_candidate_details(resume_text)

    required_skills = read_job_description(jd_path)

    matched, missing, score = match_candidate(
        candidate["Skills"], required_skills
    )

    print("\nCANDIDATE INFORMATION")

    for key, value in candidate.items():
        print(f"{key}: {value}")

    print("\nJOB REQUIREMENTS")
    print(required_skills)

    print("\nMATCHING RESULTS")
    print("Matched Skills:", matched)
    print("Missing Skills:", missing)
    print(f"Skill Match Score: {score:.2f}%")

    print("\nSCREENING STATUS:")

    if score >= 70:
        print("Strong skill match - Recruiter review recommended")
    elif score >= 40:
        print("Partial skill match - Further review recommended")
    else:
        print("Low skill match - Manual review recommended")

    os.makedirs("output", exist_ok=True)

    with open("output/extracted_resume.txt", "w",
              encoding="utf-8") as file:
        file.write(resume_text)

    print("\nScreening completed successfully!")

