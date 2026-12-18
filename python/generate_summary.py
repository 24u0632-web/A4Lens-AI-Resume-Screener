
import csv
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

csv_path = os.path.join(
    BASE_DIR, "output", "screening_results.csv"
)

summary_path = os.path.join(
    BASE_DIR, "output", "screening_summary.txt"
)

total = 0
strong = 0
moderate = 0
low = 0

with open(csv_path, "r", encoding="utf-8-sig", newline="") as file:
    reader = csv.DictReader(file)

    for row in reader:
        total += 1
        score = float(row["Skill Match Score"])

        if score >= 70:
            strong += 1
        elif score >= 40:
            moderate += 1
        else:
            low += 1

summary = f"""
AI RESUME SCREENING REPORT
=========================

Total Candidates Screened: {total}

Strong Matches (70%+): {strong}
Moderate Matches (40-69%): {moderate}
Low Matches (Below 40%): {low}

Screening completed successfully.
"""

with open(summary_path, "w", encoding="utf-8") as file:
    file.write(summary)

print(summary)
print("Summary saved to:", summary_path)
