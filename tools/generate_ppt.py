from pptx import Presentation
from pptx.util import Inches, Pt
import os


def add_bullet_slide(prs, title, bullets):
    layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title
    tf = slide.shapes.placeholders[1].text_frame
    tf.clear()
    for i, b in enumerate(bullets):
        if i == 0:
            tf.text = b
        else:
            p = tf.add_paragraph()
            p.text = b
            p.level = 1


def main():
    prs = Presentation()

    # Title slide
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    slide.shapes.title.text = "Skill Gap Analyzer"
    slide.placeholders[1].text = "A concise overview of the project"

    # Overview
    add_bullet_slide(
        prs,
        "Project Overview",
        [
            "Web app to analyze skill gaps and recommend roles/skills",
            "Backend: Flask API with SQLite/SQLAlchemy",
            "Frontend: React + Vite, interactive assessment UI",
            "Data: job_postings.csv + role_skill_catalog.csv + questions",
        ],
    )

    # Architecture
    add_bullet_slide(
        prs,
        "Architecture",
        [
            "Frontend served by Vite (port 5173)",
            "Backend Flask app exposes /api/* endpoints (port 5000)",
            "Data processing in data_processing/*.py provides analyzer logic",
            "SQLite database persisted as skill_gap.db by default",
        ],
    )

    # Backend details
    add_bullet_slide(
        prs,
        "Backend Details",
        [
            "Entry point: backend/app.py -> create_app()",
            "Blueprint: backend/app/routes.py defines API endpoints",
            "Auth, models, and DB managed under backend/app/",
            "Key deps: Flask, Flask-SQLAlchemy, pandas, numpy",
        ],
    )

    # Frontend details
    add_bullet_slide(
        prs,
        "Frontend Details",
        [
            "Built with React and Vite under frontend/src/",
            "Components: AssessmentQuiz, RecommendationResults, AuthPage",
            "Exports PDF reports using jspdf in utils/pdfReport.js",
        ],
    )

    # Data
    add_bullet_slide(
        prs,
        "Data",
        [
            "data/job_postings.csv: scraped job postings",
            "data/role_skill_catalog.csv: mapping roles -> skills",
            "data/assessment_questions.json: quiz questions",
        ],
    )

    # How to run
    add_bullet_slide(
        prs,
        "How to Run (local)",
        [
            "Create venv and install backend deps:",
            ".venv\\Scripts\\python.exe -m pip install -r backend/requirements.txt",
            ".venv\\Scripts\\python.exe backend/app.py (runs on port 5000)",
            "In frontend: npm install && npm run dev -- --host (runs on 5173)",
        ],
    )

    # API endpoints
    add_bullet_slide(
        prs,
        "Important API Endpoints",
        [
            "/api/health - health check",
            "/api/auth/register and /api/auth/login - user auth",
            "/api/recommend - role/skill recommendations",
            "/api/assessment/questions and /api/assessment/submit - quiz flow",
            "/api/trends/roles and /api/trends/skills - trending data",
        ],
    )

    # Next steps / Improvements
    add_bullet_slide(
        prs,
        "Next Steps",
        [
            "Add integration tests for API and frontend flows",
            "Persist more job data and schedule periodic updates",
            "Add user profiles and progress tracking",
            "Improve UI/UX and add screenshots to slides",
        ],
    )

    out_dir = os.path.join("docs")
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, "Skill_Gap_Analyzer_presentation.pptx")
    prs.save(out_path)
    print(f"Presentation written to: {out_path}")


if __name__ == "__main__":
    main()
