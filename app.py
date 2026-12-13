
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file
import sqlite3
import os
import re
from xml.sax.saxutils import escape

from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

from pypdf import PdfReader
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    HRFlowable
)


app = Flask(
    __name__,
    static_folder="Static",
    static_url_path="/static"
)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-secret-key")

UPLOAD_FOLDER = "uploads"
GENERATED_FOLDER = "generated"

ALLOWED_EXTENSIONS = {"pdf", "docx"}

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["GENERATED_FOLDER"] = GENERATED_FOLDER

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_FOLDER, exist_ok=True)


# ----------------------------------
# FILE VALIDATION
# ----------------------------------

def allowed_file(filename):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS
    )


# ----------------------------------
# RESUME TEXT EXTRACTION
# ----------------------------------

def extract_resume_text(file_path):

    extension = file_path.rsplit(".", 1)[1].lower()

    if extension == "pdf":
        reader = PdfReader(file_path)
        return "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

    elif extension == "docx":
        doc = Document(file_path)

        paragraphs = [
            paragraph.text
            for paragraph in doc.paragraphs
        ]

        for table in doc.tables:
            for row in table.rows:
                paragraphs.append(
                    " | ".join(cell.text for cell in row.cells)
                )

        return "\n".join(paragraphs)

    return ""


# ----------------------------------
# DATABASE CONNECTION
# ----------------------------------

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_PATH = os.path.join(BASE_DIR, "users.db")


def get_db_connection():

    conn = sqlite3.connect(DATABASE_PATH)
    conn.row_factory = sqlite3.Row

    return conn


def init_db():

    conn = get_db_connection()

    conn.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            age INTEGER NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()

    
init_db()
# ----------------------------------
# KEYWORD EXTRACTION
# ----------------------------------

def extract_keywords(text):

    stop_words = {
        "the", "and", "for", "with", "you", "your",
        "are", "was", "were", "this", "that", "from",
        "have", "has", "had", "will", "can", "our",
        "their", "they", "them", "who", "what", "when",
        "where", "how", "all", "any", "not", "but",
        "job", "role", "work", "working", "candidate",
        "experience", "years", "year", "required",
        "requirements", "responsibilities", "responsibility",
        "skills", "ability", "good", "strong", "knowledge",
        "preferred", "plus", "must", "should", "apply",
        "company", "degree", "looking", "time", "position",
        "abc", "pvt", "ltd", "technologies", "technology",
        "inc", "private", "limited", "organization",
        "organisation", "including", "using", "within",
        "across", "provide", "support", "team", "teams",
        "etc", "one", "two", "new", "based", "well",
        "workplace", "environment", "various", "different",
        "responsible", "able", "help", "ensure", "develop",
        "perform", "create", "maintain", "manage",
        "related", "relevant", "demonstrate", "strongly",
        "excellent", "effective", "high", "join",
        "opportunity", "freshers", "fresher", "bachelor",
        "bachelors", "university", "college", "education",
        "qualification", "qualifications", "day", "daily"
    }

    plural_map = {
        "dashboards": "dashboard",
        "reports": "report",
        "databases": "database",
        "visualizations": "visualization",
        "charts": "chart",
        "projects": "project",
        "analyses": "analysis",
        "technologies": "technology",
        "tools": "tool",
        "skills": "skill",
        "models": "model",
        "applications": "application",
        "systems": "system",
        "insights": "insight",
        "queries": "query",
        "documents": "document"
    }

    text = text.lower()

    words = re.findall(
        r"(?<![a-z0-9])(?:c\+\+|c#|\.net|[a-z][a-z0-9+#]*)(?![a-z0-9])",
        text
    )

    keywords = set()

    for word in words:

        word = word.strip(".,:;!?()[]{}\"'")
        word = plural_map.get(word, word)

        if len(word) > 2 and word not in stop_words:
            keywords.add(word)

    return keywords


# ----------------------------------
# BUILD UPDATED RESUME
# ----------------------------------

def build_updated_resume_text(resume_text, matched_keywords):

    # Preserve original information.
    # Do not add unverified skills or experience.
    return resume_text.strip()


# ----------------------------------
# ORGANISE RESUME CONTENT
# ----------------------------------

def organise_resume(resume_text):

    section_names = {
        "professional summary": "Professional Summary",
        "summary": "Professional Summary",
        "profile": "Professional Summary",
        "career objective": "Career Objective",
        "objective": "Career Objective",

        "technical skills": "Technical Skills",
        "technical skill": "Technical Skills",
        "key skills": "Technical Skills",
        "skills": "Technical Skills",
        "core skills": "Technical Skills",

        "professional experience": "Experience",
        "professional experience projects": "Projects",
        "work experience": "Experience",
        "employment history": "Experience",
        "experience": "Experience",
        "internship": "Internship",
        "internships": "Internship",

        "projects": "Projects",
        "personal projects": "Projects",
        "academic projects": "Projects",
        "project experience": "Projects",

        "education": "Education",
        "educational qualification": "Education",
        "educational qualifications": "Education",
        "academic qualification": "Education",
        "academic qualifications": "Education",

        "certifications": "Certifications",
        "certificates": "Certifications",
        "licenses and certifications": "Certifications",

        "achievements": "Achievements",
        "awards": "Achievements",
        "activities": "Activities",
        "extracurricular activities": "Activities",
        "languages": "Languages",
        "language": "Languages",
        "interests": "Interests",
        "hobbies": "Interests",
        "additional information": "Additional Information"
    }

    section_order = [
        "Professional Summary",
        "Career Objective",
        "Technical Skills",
        "Experience",
        "Internship",
        "Projects",
        "Education",
        "Certifications",
        "Achievements",
        "Activities",
        "Languages",
        "Interests",
        "Additional Information"
    ]

    lines = []

    for raw_line in resume_text.splitlines():

        line = raw_line.strip()

        if not line:
            continue

        if re.fullmatch(r"page\s*\d+", line, flags=re.IGNORECASE):
            continue

        lines.append(line)

    name = "RESUME"
    name_index = None

    heading_words = {
        "professional", "summary", "technical", "skills", "education",
        "experience", "projects", "certifications", "additional",
        "information", "objective", "achievements", "activities",
        "languages", "interests", "hobbies"
    }

    for index, line in enumerate(lines[:35]):

        cleaned = re.sub(r"[^A-Za-z ]", "", line).strip()
        words = cleaned.split()

        if (
            2 <= len(words) <= 4
            and cleaned.isupper()
            and len(cleaned) >= 5
            and "@" not in line
            and not any(
                word.lower() in heading_words
                for word in words
            )
        ):
            name = cleaned
            name_index = index
            break

    if name_index is not None:
        lines.pop(name_index)

    contact_lines = []
    remaining_lines = []

    for line in lines:

        lower_line = line.lower()

        is_contact = (
            "@" in line
            or bool(re.search(r"\+?\d[\d\s().-]{7,}", line))
            or "linkedin" in lower_line
            or "github" in lower_line
            or "www." in lower_line
        )

        if is_contact and len(contact_lines) < 5:
            contact_lines.append(line)
        else:
            remaining_lines.append(line)

    sections = {}
    current_heading = "Additional Information"
    current_content = []

    def save_current_section():

        nonlocal current_content

        if current_content:
            sections.setdefault(current_heading, [])
            sections[current_heading].extend(current_content)

        current_content = []

    for line in remaining_lines:

        heading_key = re.sub(r"[^a-z ]", " ", line.lower())
        heading_key = " ".join(heading_key.split())

        if heading_key in section_names:

            save_current_section()
            current_heading = section_names[heading_key]
            current_content = []
            continue

        if (
            heading_key in {"databases tools", "database tools"}
            and current_heading == "Additional Information"
        ):
            save_current_section()
            current_heading = "Technical Skills"
            current_content = []
            current_content.append(line)
            continue

        current_content.append(line)

    save_current_section()

    ordered_sections = []

    for heading in section_order:

        content = sections.get(heading, [])

        if content:
            ordered_sections.append((heading, content))

    for heading, content in sections.items():

        if heading not in section_order and content:
            ordered_sections.append((heading, content))

    return name, contact_lines, ordered_sections


# ----------------------------------
# CREATE PROFESSIONAL DOCX AND PDF
# ----------------------------------

def create_resume_files(user_id, resume_text):

    docx_path = os.path.join(
        app.config["GENERATED_FOLDER"],
        f"user_{user_id}_updated_resume.docx"
    )

    pdf_path = os.path.join(
        app.config["GENERATED_FOLDER"],
        f"user_{user_id}_updated_resume.pdf"
    )

    name, contact_lines, sections = organise_resume(resume_text)

    # ==================================
    # PROFESSIONAL DOCX - COMPACT FORMAT
    # ==================================

    doc = Document()

    page = doc.sections[0]

    page.top_margin = Inches(0.30)
    page.bottom_margin = Inches(0.30)
    page.left_margin = Inches(0.45)
    page.right_margin = Inches(0.45)

    normal = doc.styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(8)
    normal.font.color.rgb = RGBColor(45, 55, 72)
    normal.paragraph_format.space_after = Pt(1)

    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_para.paragraph_format.space_after = Pt(2)

    name_run = name_para.add_run(name.upper())
    name_run.bold = True
    name_run.font.name = "Aptos Display"
    name_run.font.size = Pt(17)
    name_run.font.color.rgb = RGBColor(23, 54, 93)

    for contact in contact_lines:

        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_after = Pt(1)

        run = para.add_run(contact)
        run.font.size = Pt(7.5)
        run.font.color.rgb = RGBColor(90, 100, 115)

    divider = doc.add_paragraph()
    divider.paragraph_format.space_before = Pt(1)
    divider.paragraph_format.space_after = Pt(3)

    pPr = divider._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "14")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "17365D")
    borders.append(bottom)
    pPr.append(borders)

    for heading, content in sections:

        heading_para = doc.add_paragraph()
        heading_para.paragraph_format.space_before = Pt(4)
        heading_para.paragraph_format.space_after = Pt(2)

        heading_run = heading_para.add_run(heading.upper())
        heading_run.bold = True
        heading_run.font.size = Pt(9)
        heading_run.font.color.rgb = RGBColor(23, 54, 93)

        for line in content:

            line = line.strip()

            if not line:
                continue

            para = doc.add_paragraph()
            para.paragraph_format.space_after = Pt(1)

            if re.match(r"^[-•*]\s*", line):

                line = re.sub(r"^[-•*]\s*", "", line)
                para.paragraph_format.left_indent = Inches(0.12)

                run = para.add_run("•  " + line)

            else:
                para.paragraph_format.left_indent = Inches(0.02)
                run = para.add_run(line)

            run.font.size = Pt(8)
            run.font.color.rgb = RGBColor(45, 55, 72)

    doc.save(docx_path)

    # ==================================
    # PROFESSIONAL PDF - COMPACT FORMAT
    # ==================================

    styles = getSampleStyleSheet()

    name_style = ParagraphStyle(
        "CandidateName",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=18,
        alignment=1,
        textColor=colors.HexColor("#17365D"),
        spaceAfter=3
    )

    contact_style = ParagraphStyle(
        "Contact",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=7,
        leading=8,
        alignment=1,
        textColor=colors.HexColor("#596579"),
        spaceAfter=1
    )

    heading_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=8.5,
        leading=10,
        textColor=colors.HexColor("#17365D"),
        spaceBefore=4,
        spaceAfter=2,
        keepWithNext=True
    )

    body_style = ParagraphStyle(
        "ResumeBody",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=7.2,
        leading=8.5,
        textColor=colors.HexColor("#2D3748"),
        spaceAfter=1,
        wordWrap="CJK"
    )

    bullet_style = ParagraphStyle(
        "ResumeBullet",
        parent=body_style,
        leftIndent=10,
        firstLineIndent=-7,
        spaceAfter=1
    )

    pdf = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        rightMargin=8 * mm,
        leftMargin=8 * mm,
        topMargin=7 * mm,
        bottomMargin=7 * mm,
        title="Professional Resume"
    )

    story = []

    story.append(
        Paragraph(escape(name.upper()), name_style)
    )

    for contact in contact_lines:

        story.append(
            Paragraph(escape(contact), contact_style)
        )

    story.append(Spacer(1, 2 * mm))

    story.append(
        HRFlowable(
            width="100%",
            thickness=1.5,
            color=colors.HexColor("#17365D"),
            spaceBefore=1,
            spaceAfter=2
        )
    )

    for heading, content in sections:

        story.append(
            Paragraph(escape(heading.upper()), heading_style)
        )

        for line in content:

            line = line.strip()

            if not line:
                continue

            if re.match(r"^[-•*]\s*", line):

                line = re.sub(r"^[-•*]\s*", "", line)

                story.append(
                    Paragraph(
                        "&#8226;&nbsp;&nbsp;" + escape(line),
                        bullet_style
                    )
                )

            else:

                story.append(
                    Paragraph(
                        escape(line),
                        body_style
                    )
                )

    def add_page_number(canvas, document):

        canvas.saveState()

        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(
            colors.HexColor("#718096")
        )

        canvas.drawCentredString(
            A4[0] / 2,
            5 * mm,
            f"Page {document.page}"
        )

        canvas.restoreState()

    pdf.build(
        story,
        onFirstPage=add_page_number,
        onLaterPages=add_page_number
    )

    return docx_path, pdf_path


# ----------------------------------
# HOME
# ----------------------------------

@app.route("/")
def home():

    return render_template("index.html")


# ----------------------------------
# SIGNUP
# ----------------------------------

@app.route("/signup", methods=["GET", "POST"])
def signup():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        age = request.form.get("age", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not all([name, age, email, password, confirm_password]):

            flash("Please fill in all fields.", "error")
            return redirect(url_for("signup"))

        try:
            age = int(age)

        except ValueError:

            flash("Please enter a valid age.", "error")
            return redirect(url_for("signup"))

        if age < 1 or age > 120:

            flash("Please enter a valid age.", "error")
            return redirect(url_for("signup"))

        if password != confirm_password:

            flash("Passwords do not match.", "error")
            return redirect(url_for("signup"))

        if len(password) < 8:

            flash("Password must contain at least 8 characters.", "error")
            return redirect(url_for("signup"))

        conn = get_db_connection()

        try:

            hashed_password = generate_password_hash(password)

            conn.execute(
                """
                INSERT INTO users (name, age, email, password)
                VALUES (?, ?, ?, ?)
                """,
                (name, age, email, hashed_password)
            )

            conn.commit()

            flash("Registration successful! Please login.", "success")

            return redirect(url_for("login"))

        except sqlite3.IntegrityError:

            flash("This email is already registered.", "error")

            return redirect(url_for("signup"))

        finally:
            conn.close()

    return render_template("signup.html")


# ----------------------------------
# LOGIN
# ----------------------------------

@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        conn = get_db_connection()

        user = conn.execute(
            "SELECT * FROM users WHERE email = ?",
            (email,)
        ).fetchone()

        conn.close()

        if user and check_password_hash(user["password"], password):

            session.clear()

            session["user_id"] = user["id"]
            session["user_name"] = user["name"]

            return redirect(url_for("dashboard"))

        flash("Invalid email or password.", "error")

        return redirect(url_for("login"))

    return render_template("login.html")


# ----------------------------------
# DASHBOARD
# ----------------------------------

@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:

        flash("Please login first.", "error")

        return redirect(url_for("login"))

    return render_template(
        "dashboard.html",
        name=session.get("user_name", ""),
        resume_text=session.get("resume_text", ""),
        ats_score=session.get("ats_score"),
        matched_keywords=session.get("matched_keywords", []),
        missing_keywords=session.get("missing_keywords", []),
        suggestions=session.get("suggestions", []),
        updated_resume_text=""
    )


# ----------------------------------
# UPLOAD RESUME
# ----------------------------------

@app.route("/upload_resume", methods=["POST"])
def upload_resume():

    if "user_id" not in session:

        flash("Please login first.", "error")

        return redirect(url_for("login"))

    if "resume" not in request.files:

        flash("Please select a resume.", "error")

        return redirect(url_for("dashboard"))

    file = request.files["resume"]

    if file.filename == "":

        flash("No file selected.", "error")

        return redirect(url_for("dashboard"))

    if not allowed_file(file.filename):

        flash("Only PDF and DOCX files are supported.", "error")

        return redirect(url_for("dashboard"))

    filename = secure_filename(file.filename)

    filename = f"user_{session['user_id']}_{filename}"

    file_path = os.path.join(
        app.config["UPLOAD_FOLDER"],
        filename
    )

    file.save(file_path)

    try:

        resume_text = extract_resume_text(file_path)

        if not resume_text.strip():

            flash(
                "No text found. Please upload a text-based PDF or DOCX.",
                "error"
            )

        else:

            session["resume_text"] = resume_text

            for key in (
                "ats_score",
                "matched_keywords",
                "missing_keywords",
                "suggestions"
            ):
                session.pop(key, None)

            flash(
                "Resume uploaded and text extracted successfully!",
                "success"
            )

    except Exception as error:

        print("Resume extraction error:", error)

        flash("Unable to extract resume text.", "error")

    return redirect(url_for("dashboard"))


# ----------------------------------
# ANALYZE RESUME
# ----------------------------------

@app.route("/analyze_resume", methods=["POST"])
def analyze_resume():

    if "user_id" not in session:

        flash("Please login first.", "error")

        return redirect(url_for("login"))

    resume_text = session.get("resume_text", "")

    job_description = request.form.get(
        "job_description", ""
    ).strip()

    if not resume_text:

        flash("Please upload your resume first.", "error")

        return redirect(url_for("dashboard"))

    if not job_description:

        flash("Please enter Job Description.", "error")

        return redirect(url_for("dashboard"))

    resume_keywords = extract_keywords(resume_text)
    jd_keywords = extract_keywords(job_description)

    matched_keywords = sorted(
        resume_keywords.intersection(jd_keywords)
    )

    missing_keywords = sorted(
        jd_keywords.difference(resume_keywords)
    )

    total_keywords = len(jd_keywords)

    if total_keywords > 0:
        ats_score = round(
            len(matched_keywords) / total_keywords * 100
        )
    else:
        ats_score = 0

    suggestions = []

    if not jd_keywords:

        suggestions.append(
            "Job Description does not contain enough relevant keywords. "
            "Please enter a detailed Job Description."
        )

    else:

        if missing_keywords:

            suggestions.append(
                "Review missing keywords and add only those skills "
                "that genuinely match your experience."
            )

        if ats_score < 50:

            suggestions.append(
                "Your resume has low keyword coverage. "
                "Improve your Skills and Experience sections."
            )

        elif ats_score < 75:

            suggestions.append(
                "Your resume has moderate keyword coverage. "
                "Add relevant skills and projects that you genuinely know."
            )

        else:

            suggestions.append(
                "Your resume has good keyword coverage. "
                "Review formatting and accuracy before applying."
            )

    session["ats_score"] = ats_score
    session["matched_keywords"] = matched_keywords
    session["missing_keywords"] = missing_keywords
    session["suggestions"] = suggestions

    return render_template(
        "dashboard.html",
        name=session["user_name"],
        resume_text=resume_text,
        ats_score=ats_score,
        matched_keywords=matched_keywords,
        missing_keywords=missing_keywords,
        suggestions=suggestions,
        updated_resume_text=""
    )


# ----------------------------------
# GENERATE UPDATED RESUME
# ----------------------------------

@app.route("/generate_resume", methods=["POST"])
def generate_resume():

    if "user_id" not in session:

        flash("Please login first.", "error")

        return redirect(url_for("login"))

    resume_text = session.get("resume_text", "")
    matched_keywords = session.get("matched_keywords", [])

    if not resume_text:

        flash("Please upload your resume first.", "error")

        return redirect(url_for("dashboard"))

    if session.get("ats_score") is None:

        flash("Please analyze your resume first.", "error")

        return redirect(url_for("dashboard"))

    updated_text = build_updated_resume_text(
        resume_text,
        matched_keywords
    )

    try:

        create_resume_files(
            session["user_id"],
            updated_text
        )

        flash(
            "Professional resume generated successfully in PDF and DOCX!",
            "success"
        )

        return render_template(
            "dashboard.html",
            name=session["user_name"],
            resume_text=resume_text,
            ats_score=session.get("ats_score"),
            matched_keywords=matched_keywords,
            missing_keywords=session.get("missing_keywords", []),
            suggestions=session.get("suggestions", []),
            updated_resume_text=updated_text
        )

    except Exception as error:

        print("Resume generation error:", error)

        flash(
            "Unable to generate resume. Please try again.",
            "error"
        )

        return redirect(url_for("dashboard"))


# ----------------------------------
# DOWNLOAD RESUME
# ----------------------------------

@app.route("/download_resume/<file_format>")
def download_resume(file_format):

    if "user_id" not in session:

        flash("Please login first.", "error")

        return redirect(url_for("login"))

    if file_format not in {"pdf", "docx"}:

        flash("Unsupported file format.", "error")

        return redirect(url_for("dashboard"))

    filename = (
        f"user_{session['user_id']}_updated_resume.{file_format}"
    )

    file_path = os.path.join(
        app.config["GENERATED_FOLDER"],
        filename
    )

    if not os.path.isfile(file_path):

        flash(
            "Please generate your updated resume first.",
            "error"
        )

        return redirect(url_for("dashboard"))

    return send_file(
        file_path,
        as_attachment=True,
        download_name=f"Updated_Resume.{file_format}"
    )


# ----------------------------------
# LOGOUT
# ----------------------------------

@app.route("/logout")
def logout():

    session.clear()

    flash("You have been logged out.", "success")

    return redirect(url_for("home"))


# ----------------------------------
# RUN APPLICATION
# ----------------------------------
if __name__ == "__main__":
    app.run(debug=True)