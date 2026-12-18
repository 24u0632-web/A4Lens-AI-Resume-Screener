
import pymupdf
import re
from sentence_transformers import SentenceTransformer, util

print("Loading AI model...")

model = SentenceTransformer("all-MiniLM-L6-v2")

# Read resume
document = pymupdf.open("resumes/candidate1.pdf")

resume_text = "\n".join(
    page.get_text() for page in document
)

document.close()

# Divide resume into sentences
sentences = re.split(r'(?<=[.!?])\s+|\n+', resume_text)

sentences = [
    sentence.strip()
    for sentence in sentences
    if len(sentence.strip()) > 5
]

# Read job description
with open(
    "job_description/python_developer.txt",
    "r",
    encoding="utf-8"
) as file:
    jd_text = file.read()

match = re.search(
    r"REQUIRED SKILLS:\s*\n?([^\n]+)",
    jd_text,
    re.IGNORECASE
)

if not match:
    raise ValueError("Required skills not found!")

required_skills = [
    skill.strip().rstrip(".")
    for skill in match.group(1).split(",")
    if skill.strip()
]

# Encode all resume sentences once
resume_embeddings = model.encode(
    sentences,
    convert_to_tensor=True
)

print("\nAI RESUME EVIDENCE ANALYSIS")
print("===========================")

for skill in required_skills:

    skill_embedding = model.encode(
        skill,
        convert_to_tensor=True
    )

    scores = util.cos_sim(
        skill_embedding,
        resume_embeddings
    )[0]

    best_index = scores.argmax().item()
    best_score = scores[best_index].item()

    print(f"\nSkill: {skill}")
    print(f"Similarity: {best_score:.4f}")
    print(f"Resume evidence: {sentences[best_index]}")

print("\nAI evidence analysis completed!")
