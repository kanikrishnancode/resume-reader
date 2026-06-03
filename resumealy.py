import argparse
import os
import re
import sqlite3
import sys
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Font, PatternFill
from docx import Document as DocxDocument
from PyPDF2 import PdfReader


SUPPORTED_EXTENSIONS = {".pdf", ".doc", ".docx"}
DEFAULT_DOWNLOADS = Path.home() / "Downloads"
DB_PATH = Path(__file__).with_name("resume_automation.db")
EXCEL_OUTPUT = Path(__file__).with_name("Resume_Master.xlsx")


def normalize_whitespace(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def extract_text_from_pdf(file_path: Path) -> str:
    text_chunks = []
    try:
        reader = PdfReader(str(file_path))
        for page in reader.pages:
            page_text = page.extract_text() or ""
            text_chunks.append(page_text)
    except Exception:
        try:
            import pdfplumber

            with pdfplumber.open(str(file_path)) as pdf:
                for page in pdf.pages:
                    text_chunks.append(page.extract_text() or "")
        except Exception:
            return ""
    return "\n".join(text_chunks)


def extract_text_from_doc(file_path: Path) -> str:
    try:
        import win32com.client

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(file_path))
        text = doc.Content.Text
        doc.Close(False)
        word.Quit()
        return text
    except Exception:
        return ""


def extract_text_from_docx(file_path: Path) -> str:
    try:
        doc = DocxDocument(str(file_path))
        return "\n".join([p.text for p in doc.paragraphs])
    except Exception:
        return ""


def extract_text(file_path: Path) -> str:
    suffix = file_path.suffix.lower()
    if suffix == ".pdf":
        return extract_text_from_pdf(file_path)
    if suffix == ".doc":
        return extract_text_from_doc(file_path)
    if suffix == ".docx":
        return extract_text_from_docx(file_path)
    return ""


def find_email(text: str) -> str:
    matches = re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
    return matches[0] if matches else ""


def find_mobile(text: str) -> str:
    matches = re.findall(r"(?:\+?\d[\s-]?)?(?:\(?\d{2,4}\)?[\s-]?)\d{3}[\s-]?\d{4}", text)
    for candidate in matches:
        digits = re.sub(r"\D", "", candidate)
        if len(digits) >= 10:
            return digits[-10:]
    return ""


def find_name(text: str) -> str:
    lines = [normalize_whitespace(line) for line in text.splitlines() if normalize_whitespace(line)]
    for line in lines[:12]:
        if re.search(r"\b[A-Z][a-z]+\s+[A-Z][a-z]+\b", line):
            return line
    return ""


def find_location(text: str) -> str:
    location_patterns = [
        r"Location\s*[:\-]\s*([A-Za-z,\- ]+)",
        r"Address\s*[:\-]\s*([A-Za-z,\- ]+)",
        r"\b(Bangalore|Bengaluru|Hyderabad|Pune|Mumbai|Delhi|Chennai|Kolkata|Noida|Gurgaon|Gurugram)\b",
    ]
    for pattern in location_patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return normalize_whitespace(match.group(1) if match.lastindex else match.group(0))
    return ""


def find_experience(text: str) -> str:
    patterns = [
        r"(\d+(?:\.\d+)?)\s+years?\s+of\s+experience",
        r"Experience\s*[:\-]\s*(\d+(?:\.\d+)?)\s+years?",
        r"Total\s+Experience\s*[:\-]\s*(\d+(?:\.\d+)?)\s+years?",
        r"(\d+(?:\.\d+)?)\s+yrs?",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1)
    return "0"


def find_company(text: str) -> str:
    patterns = [
        r"Current\s+Company\s*[:\-]\s*([A-Za-z0-9&.,'() /-]+)",
        r"Company\s*[:\-]\s*([A-Za-z0-9&.,'() /-]+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return normalize_whitespace(match.group(1))
    return ""


def find_designation(text: str) -> str:
    patterns = [
        r"Designation\s*[:\-]\s*([A-Za-z0-9&.,'() /-]+)",
        r"Current\s+Role\s*[:\-]\s*([A-Za-z0-9&.,'() /-]+)",
        r"Job\s+Title\s*[:\-]\s*([A-Za-z0-9&.,'() /-]+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return normalize_whitespace(match.group(1))
    return ""


def find_skills(text: str) -> str:
    common_skills = [
        "Python", "Java", "C++", "SQL", "MySQL", "PostgreSQL", "MongoDB", "Excel", "Power BI",
        "Tableau", "Pandas", "NumPy", "FastAPI", "Machine Learning", "AI", "Data Analysis",
        "Recruitment", "HR", "Finance", "Corporate Actions", "Fixed Income", "Operations",
        "Content Writing", "Software Engineering", "JavaScript", "React", "Node", "AWS", "Azure",
        "Docker", "Kubernetes", "Git", "Linux"
    ]
    found = [skill for skill in common_skills if re.search(rf"\b{re.escape(skill)}\b", text, re.IGNORECASE)]
    return ", ".join(found[:20])


def find_education(text: str) -> str:
    education_patterns = [
        r"Education\s*[:\-]\s*([A-Za-z0-9.,() /-]+)",
        r"Degree\s*[:\-]\s*([A-Za-z0-9.,() /-]+)",
        r"(B\.Tech|B\.E|M\.Tech|MBA|BCA|B\.Com|M\.Com|B\.Sc|M\.Sc|Diploma|Bachelor|Master|PhD)",
    ]
    for pattern in education_patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return normalize_whitespace(match.group(1) if match.lastindex else match.group(0))
    return ""


def categorize_experience(years: float) -> str:
    if years <= 1:
        return "Fresher"
    if years <= 3:
        return "Junior"
    if years <= 7:
        return "Mid-Level"
    return "Senior"


def infer_functional_category(skills: str) -> str:
    skill_text = skills.lower()
    mapping = {
        "hr": "HR",
        "recruitment": "Recruitment",
        "finance": "Finance",
        "fixed income": "Fixed Income",
        "corporate actions": "Corporate Actions",
        "data analyst": "Data Analyst",
        "python": "Python Developer",
        "software engineer": "Software Engineer",
        "content": "Content Specialist",
        "operations": "Operations",
    }
    for keyword, category in mapping.items():
        if keyword in skill_text or keyword.replace(" ", "") in skill_text:
            return category
    return "Other"


def init_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS candidates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_name TEXT,
            candidate_name TEXT,
            email TEXT,
            mobile TEXT,
            location TEXT,
            total_experience REAL,
            current_company TEXT,
            designation TEXT,
            skills TEXT,
            education TEXT,
            experience_category TEXT,
            functional_category TEXT,
            duplicate_flag INTEGER DEFAULT 0,
            resume_path TEXT,
            status TEXT DEFAULT 'New'
        )
    """)
    conn.commit()
    return conn


def find_duplicate(conn: sqlite3.Connection, email: str, mobile: str) -> bool:
    if not email and not mobile:
        return False
    cursor = conn.execute(
        "SELECT 1 FROM candidates WHERE (email=? OR mobile=?) AND email<>'' AND mobile<>'' LIMIT 1",
        (email, mobile),
    )
    return cursor.fetchone() is not None


def process_resume(file_path: Path, conn: sqlite3.Connection) -> Dict[str, object]:
    text = extract_text(file_path)
    if not text.strip():
        return {}

    candidate_name = find_name(text)
    email = find_email(text)
    mobile = find_mobile(text)
    location = find_location(text)
    total_experience = float(find_experience(text) or 0)
    current_company = find_company(text)
    designation = find_designation(text)
    skills = find_skills(text)
    education = find_education(text)

    experience_category = categorize_experience(total_experience)
    functional_category = infer_functional_category(skills)
    duplicate_flag = 1 if find_duplicate(conn, email, mobile) else 0

    record = {
        "file_name": file_path.name,
        "candidate_name": candidate_name or "Unknown Candidate",
        "email": email,
        "mobile": mobile,
        "location": location,
        "total_experience": total_experience,
        "current_company": current_company,
        "designation": designation,
        "skills": skills,
        "education": education,
        "experience_category": experience_category,
        "functional_category": functional_category,
        "duplicate_flag": duplicate_flag,
        "resume_path": str(file_path),
        "status": "New",
    }

    conn.execute(
        """
        INSERT INTO candidates (
            file_name, candidate_name, email, mobile, location, total_experience,
            current_company, designation, skills, education, experience_category,
            functional_category, duplicate_flag, resume_path, status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        tuple(record[k] for k in [
            "file_name", "candidate_name", "email", "mobile", "location", "total_experience",
            "current_company", "designation", "skills", "education", "experience_category",
            "functional_category", "duplicate_flag", "resume_path", "status"
        ]),
    )
    conn.commit()
    return record


def scan_folder(folder: Path) -> List[Path]:
    if not folder.exists():
        raise FileNotFoundError(f"Folder not found: {folder}")

    return [path for path in folder.rglob("*") if path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS]


def write_master_excel(conn: sqlite3.Connection, output_path: Path) -> None:
    rows = conn.execute("""
        SELECT file_name, candidate_name, email, mobile, location, total_experience,
               current_company, designation, skills, education,
               experience_category, functional_category, duplicate_flag, resume_path, status
        FROM candidates
        ORDER BY id
    """).fetchall()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resume_Master"

    headers = [
        "File Name", "Candidate Name", "Email", "Mobile", "Location", "Total Experience",
        "Current Company", "Designation", "Skills", "Education", "Experience Category",
        "Functional Category", "Duplicate Flag", "Resume Path", "Status"
    ]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="DDEBF7")
    header_font = Font(bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    for row in rows:
        ws.append(list(row))

    for column in ws.columns:
        max_length = 0
        for cell in column:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column[0].column_letter].width = min(max_length + 2, 60)

    duplicate_sheet = wb.create_sheet("Duplicate_Summary")
    duplicate_sheet.append(["Total Records", len(rows)])
    duplicate_sheet.append(["Duplicate Candidates", sum(1 for r in rows if r[12] == 1)])

    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Resume Processing Module")
    parser.add_argument("--folder", default=str(DEFAULT_DOWNLOADS), help="Folder to scan for resumes")
    args = parser.parse_args()

    folder = Path(args.folder).expanduser().resolve()
    print(f"Scanning folder: {folder}")

    try:
        files = scan_folder(folder)
        if not files:
            print("No resume files found.")
            return

        conn = init_db()
        records = []
        for file_path in files:
            try:
                record = process_resume(file_path, conn)
                if record:
                    records.append(record)
                    print(f"Processed: {file_path.name} -> {record['candidate_name']}")
            except Exception as exc:
                print(f"Failed to process {file_path.name}: {exc}", file=sys.stderr)

        write_master_excel(conn, EXCEL_OUTPUT)
        print(f"Total resumes processed: {len(records)}")
        print(f"Database: {DB_PATH}")
        print(f"Excel report: {EXCEL_OUTPUT}")
        conn.close()
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
