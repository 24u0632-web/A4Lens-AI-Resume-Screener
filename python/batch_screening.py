import re
import csv
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pymupdf
from sentence_transformers import SentenceTransformer, util

# --------------------------------
# 1. CONFIGURATION
# --------------------------------

BASE_DIR = Path(__file__).resolve().parent.parent
RESUME_FOLDER = BASE_DIR / "resumes"
JOB_FILE = BASE_DIR / "job_description" / "python_developer.txt"
OUTPUT_FOLDER = BASE_DIR / "output"

SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".txt"}

SKILL_ALIASES = {
    "Python": ["python"],
    "SQL": ["sql"],
    "Flask": ["flask"],
    "FastAPI": ["fastapi"],
    "REST APIs": ["rest api", "rest apis"],
    "Git": ["git", "github"],
    "HTML": ["html"],
    "CSS": ["css"],
    "Database Management": [
        "sqlite", "mysql", "postgresql",
        "database management", "dbms"
    ]
}

# --------------------------------
# 2. LOAD AI MODEL
# --------------------------------

print("Loading local AI model...")
model = None


def load_model():
    global model
    if model is None:
        model = SentenceTransformer("all-MiniLM-L6-v2")


# --------------------------------
# 3. EXTRACT RESUME TEXT (PDF, DOCX, TXT)
# --------------------------------

def extract_docx_text(docx_path: Path) -> str:
    """Extract plain text from a .docx file using stdlib zipfile + XML (no extra installs)."""
    with zipfile.ZipFile(docx_path) as zf:
        xml_content = zf.read("word/document.xml")
    tree = ET.fromstring(xml_content)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    paragraphs = []
    for p in tree.findall(".//w:p", ns):
        texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
        if texts:
            paragraphs.append("".join(texts))
    return "\n".join(paragraphs)


def extract_resume_text(file_path: Path) -> str:
    suffix = file_path.suffix.lower()
    try:
        if suffix == ".pdf":
            document = pymupdf.open(file_path)
            text = "\n".join(page.get_text() for page in document)
            document.close()
            return text

        elif suffix == ".docx":
            return extract_docx_text(file_path)

        elif suffix == ".txt":
            return file_path.read_text(encoding="utf-8", errors="ignore")

        else:
            print(f"Unsupported file format skipped: {file_path.name}")
            return ""

    except Exception as error:
        print(f"Could not read {file_path.name}: {error}")
        return ""


# --------------------------------
# 4. EXTRACT CANDIDATE DETAILS
# --------------------------------

def extract_candidate_details(text: str, fallback_name: str = "Unknown"):
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    name = lines[0] if lines else fallback_name

    email = re.search(r'[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}', text)
    phone = re.search(r'(?:\+91[-\s]?)?[6-9]\d{4}[-\s]?\d{5}', text)

    return {
        "Name": name,
        "Email": email.group() if email else "Not found",
        "Phone": phone.group() if phone else "Not found"
    }


# --------------------------------
# 5. READ JOB REQUIREMENTS
# --------------------------------

def read_job_description():
    if not JOB_FILE.exists():
        raise FileNotFoundError(f"Job description not found: {JOB_FILE}")

    text = JOB_FILE.read_text(encoding="utf-8")
    match = re.search(r"REQUIRED SKILLS:\s*\n?([^\n]+)", text, re.IGNORECASE)

    if not match:
        raise ValueError("Required skills section not found!")

    return [
        skill.strip().rstrip(".")
        for skill in match.group(1).split(",")
        if skill.strip()
    ]


# --------------------------------
# 6. FIND EXPLICIT SKILL EVIDENCE
# --------------------------------

def find_skill_evidence(text, skill):
    aliases = SKILL_ALIASES.get(skill, [skill])
    sentences = re.split(r'(?<=[.!?])\s+|\n+', text)

    for sentence in sentences:
        for alias in aliases:
            pattern = r'(?<!\w)' + re.escape(alias) + r'(?!\w)'
            if re.search(pattern, sentence, re.IGNORECASE):
                return sentence.strip()
    return None


# --------------------------------
# 7. SEMANTIC EVIDENCE ANALYSIS
# --------------------------------

def semantic_evidence(text, skill):
    sentences = [
        sentence.strip()
        for sentence in re.split(r'(?<=[.!?])\s+|\n+', text)
        if len(sentence.strip()) > 5
    ]
    if not sentences:
        return "No resume evidence found", 0.0

    skill_embedding = model.encode(skill, convert_to_tensor=True)
    sentence_embeddings = model.encode(sentences, convert_to_tensor=True)
    scores = util.cos_sim(skill_embedding, sentence_embeddings)[0]
    best_index = scores.argmax().item()

    return sentences[best_index], scores[best_index].item()


# --------------------------------
# 8. SCREEN ONE CANDIDATE
# --------------------------------

def screen_candidate(resume_path: Path, required_skills):
    print(f"\nProcessing: {resume_path.name}")
    text = extract_resume_text(resume_path)

    if not text.strip():
        print(f"Skipping {resume_path.name}: no extractable text found.")
        return None

    details = extract_candidate_details(text, fallback_name=resume_path.stem)

    matched = []
    missing = []
    skill_results = []

    for skill in required_skills:
        explicit_evidence = find_skill_evidence(text, skill)
        ai_evidence, ai_score = semantic_evidence(text, skill)

        if explicit_evidence:
            matched.append(skill)
            status = "Explicit evidence found"
            evidence = explicit_evidence
        else:
            missing.append(skill)
            status = "No explicit evidence"
            evidence = ai_evidence

        skill_results.append({
            "Skill": skill,
            "Status": status,
            "Evidence": evidence,
            "AI Similarity": round(ai_score, 4)
        })

    score = (len(matched) / len(required_skills) * 100) if required_skills else 0

    return {
        "Name": details["Name"],
        "Email": details["Email"],
        "Phone": details["Phone"],
        "Matched": matched,
        "Missing": missing,
        "Score": round(score, 2),
        "Skill Results": skill_results
    }


# --------------------------------
# 9. PROCESS ALL RESUMES
# --------------------------------

def main():
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
    RESUME_FOLDER.mkdir(parents=True, exist_ok=True)

    resume_files = sorted(
        f for f in RESUME_FOLDER.iterdir()
        if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
    )

    if not resume_files:
        print("No supported resumes (PDF, DOCX, TXT) found!")
        return

    required_skills = read_job_description()
    load_model()

    print("\nAI RESUME SCREENING SYSTEM")
    print("==========================")
    print("Job: Python Developer")
    print("Resumes found:", len(resume_files))
    print("Required skills:", required_skills)

    results = []
    for resume_file in resume_files:
        result = screen_candidate(resume_file, required_skills)
        if result:
            results.append(result)

    results.sort(key=lambda candidate: candidate["Score"], reverse=True)

    print("\nFINAL CANDIDATE RANKING")
    print("======================")
    for rank, candidate in enumerate(results, 1):
        print(f"\nRank: {rank}")
        print("Name:", candidate["Name"])
        print("Email:", candidate["Email"])
        print("Phone:", candidate["Phone"])
        print("Matched Skills:", candidate["Matched"])
        print("Missing Skills:", candidate["Missing"])
        print("Skill Match Score:", candidate["Score"], "%")

    output_file = OUTPUT_FOLDER / "screening_results.csv"
    with open(output_file, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow([
            "Name", "Email", "Phone",
            "Matched Skills", "Missing Skills",
            "Skill Match Score"
        ])
        for candidate in results:
            writer.writerow([
                candidate["Name"],
                candidate["Email"],
                candidate["Phone"],
                ", ".join(candidate["Matched"]),
                ", ".join(candidate["Missing"]),
                candidate["Score"]
            ])

    print("\n------------------------------")
    print("SCREENING COMPLETED!")
    print("Results saved to:", output_file)


if __name__ == "__main__":
    main()
