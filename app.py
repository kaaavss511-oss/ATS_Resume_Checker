import html
import os
import re
import subprocess
import sys
import threading
import time
import urllib.request
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Tuple

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

import streamlit as st

from ats_scoring import calculate_score
from resume_parser import extract_text_from_resume


BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_OPTIONS = ["Classic", "Modern", "Minimal", "Elegant", "Executive", "Creative", "Tech", "Vibrant", "Editorial", "Contemporary"]
_BROWSER_OPENED_ENV = "ATS_BROWSER_OPENED"


def _get_streamlit_url() -> str:
    port = os.getenv("PORT") or os.getenv("STREAMLIT_SERVER_PORT") or "8501"
    return f"http://localhost:{port}/"


def _should_open_browser() -> bool:
    if os.environ.get(_BROWSER_OPENED_ENV) == "1":
        return False
    os.environ[_BROWSER_OPENED_ENV] = "1"
    return True


def _open_local_browser() -> None:
    if not _should_open_browser():
        return

    def _wait_and_open() -> None:
        url = _get_streamlit_url()
        for _ in range(25):
            try:
                with urllib.request.urlopen(url, timeout=0.5) as response:
                    if response.status < 500:
                        break
            except Exception:
                time.sleep(0.4)
                continue
        try:
            if sys.platform.startswith("win"):
                os.startfile(url)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", url])
            else:
                subprocess.Popen(["xdg-open", url])
        except Exception:
            pass

    threading.Thread(target=_wait_and_open, daemon=True).start()


if os.environ.get("ATS_BROWSER_OPENED", "0") != "1":
    browser_timer = threading.Timer(1.5, _open_local_browser)
    browser_timer.daemon = True
    browser_timer.start()
else:
    browser_timer = None


def _clean_list(values: str) -> List[str]:
    return [value.strip() for value in values.split(',') if value.strip()]


def load_sample_data() -> Tuple[str, str]:
    resume_path = BASE_DIR / 'sample_resume.txt'
    jd_path = BASE_DIR / 'sample_job_description.txt'
    if not resume_path.exists() or not jd_path.exists():
        raise FileNotFoundError('Sample files could not be found in the project folder.')
    return resume_path.read_text(encoding='utf-8'), jd_path.read_text(encoding='utf-8')


def _extract_keywords(text: str) -> List[str]:
    words = re.findall(r"[A-Za-z0-9+#.]+", (text or '').lower())
    stop_words = {
        'the', 'and', 'for', 'with', 'your', 'experience', 'work', 'role', 'skills', 'strong',
        'developer', 'engineer', 'analyst', 'scientist', 'team', 'company', 'project', 'projects',
        'responsible', 'manage', 'using', 'from', 'based', 'have', 'will', 'able', 'about', 'this',
        'that', 'into', 'good', 'high', 'quality', 'career', 'business', 'data', 'software', 'systems'
    }
    return [word for word in words if len(word) > 2 and word not in stop_words][:12]


def generate_resume_with_ai(target_role: str, job_description: str = '', experience_level: str = 'Mid-level') -> Dict[str, str]:
    role = (target_role or 'Professional').strip() or 'Professional'
    jd_text = job_description or ''
    keywords = _extract_keywords(f"{role} {jd_text}")
    role_key = role.lower()
    keyword_terms = [keyword.title() for keyword in keywords if keyword not in {'python', 'sql', 'api', 'apis'}]
    keyword_focus = ', '.join(keyword_terms[:4]) if keyword_terms else 'business impact'

    if 'data scientist' in role_key or 'scientist' in role_key:
        default_skills = ['Python', 'Machine Learning', 'SQL', 'Pandas', 'Statistics', 'Model Evaluation', 'Feature Engineering', 'Data Storytelling']
        summary = f"Results-oriented data professional with a strong blend of analytical thinking, statistical rigor, and business acumen, delivering insight-driven solutions that support high-impact decisions for {role}."
        experience_lines = [
            f"Applied {keyword_focus} to build reliable analytics workflows and improve reporting quality across business operations.",
            "Designed and optimized data pipelines and reporting systems that improved reliability, speed, and decision support across teams.",
            f"Partnered with stakeholders to translate complex findings into clear, executive-ready recommendations using {keyword_focus}.",
            "Delivered measurable improvements through thoughtful automation, strong analysis, and disciplined execution.",
        ]
        achievements = [
            f"Elevated reporting quality and reduced manual effort through automation powered by {keyword_focus}.",
            "Delivered data-led insights that strengthened planning accuracy, operational visibility, and business outcomes.",
            "Improved cross-functional collaboration by turning technical findings into practical, action-oriented guidance.",
        ]
    elif 'data analyst' in role_key or 'analyst' in role_key:
        default_skills = ['Excel', 'SQL', 'Power BI', 'Python', 'Data Visualization', 'Business Reporting', 'KPIs', 'Dashboard Design']
        summary = f"Insight-driven analyst with strong expertise in turning complex datasets into clear, actionable intelligence that supports smarter business decisions for {role}."
        experience_lines = [
            f"Analyzed operational and business data using {keyword_focus} to uncover trends and highlight growth opportunities.",
            "Built executive-ready dashboards and recurring reports that enabled faster, more informed decisions.",
            f"Collaborated closely with stakeholders to define KPI frameworks and strengthen reporting quality with {keyword_focus}.",
            "Standardized reporting processes to improve speed, consistency, and reliability across teams.",
        ]
        achievements = [
            f"Created reporting solutions that improved visibility into performance and operational efficiency through {keyword_focus}.",
            "Accelerated reporting cycles by standardizing workflows and reducing manual analysis effort.",
            "Strengthened executive decision-making with concise, data-backed insights and polished dashboards.",
        ]
    elif 'software' in role_key or 'developer' in role_key or 'engineer' in role_key:
        default_skills = ['Python', 'JavaScript', 'SQL', 'REST APIs', 'Git', 'Debugging', 'System Design', 'Testing']
        summary = f"Practical and impact-focused {role} with a proven record of building reliable software, improving system quality, and delivering solutions that create measurable business value."
        experience_lines = [
            f"Developed high-quality applications using {keyword_focus} to improve performance, reliability, and user experience.",
            "Collaborated effectively with cross-functional teams to deliver features, resolve issues, and support continuous product improvement.",
            f"Applied disciplined testing, debugging, and documentation practices to strengthen software quality with {keyword_focus}.",
            "Improved delivery workflows by focusing on maintainable architecture and clear technical communication.",
        ]
        achievements = [
            f"Delivered features that improved product stability and usability through thoughtful implementation of {keyword_focus}.",
            "Strengthened team efficiency by introducing cleaner development workflows and clearer technical documentation.",
            "Built dependable solutions that aligned technical execution with business goals and end-user needs.",
        ]
    else:
        default_skills = ['Communication', 'Problem Solving', 'Project Coordination', 'Microsoft Office', 'Teamwork', 'Adaptability', 'Stakeholder Management', 'Process Improvement']
        summary = f"Adaptable and dependable professional with a strong record of learning quickly, contributing to team goals, and supporting {role} responsibilities with focus, initiative, and consistency."
        experience_lines = [
            f"Contributed meaningfully to team objectives through strong organization, thoughtful execution, and a solution-oriented approach to {keyword_focus}.",
            "Handled responsibilities with meticulous attention to detail, reliability, and a commitment to continuous improvement.",
            f"Built strong working relationships with stakeholders to support smooth execution and high-quality delivery through {keyword_focus}.",
            "Improved team effectiveness by aligning daily work with larger business priorities and clear communication.",
        ]
        achievements = [
            f"Consistently supported project goals with dependable delivery, clear communication, and proactive follow-through around {keyword_focus}.",
            "Strengthened collaboration and improved workflows through practical process improvements and team support.",
            "Delivered results with initiative, ownership, and a strong commitment to quality and consistency.",
        ]

    skill_candidates = [skill for skill in default_skills if skill] + [keyword.title() for keyword in keywords if keyword not in {'python', 'sql', 'api', 'apis'}]
    skills = ', '.join(dict.fromkeys(skill_candidates[:12]))
    experience = '\n'.join([f"- {line}" for line in experience_lines])
    achievements_text = '\n'.join([f"- {line}" for line in achievements])

    return {
        'name': 'Aarav Sharma',
        'email': 'aarav@example.com',
        'phone': '+91 98765 43210',
        'location': 'Bengaluru, India',
        'summary': summary,
        'skills': skills,
        'experience': experience,
        'education': 'B.Tech / B.E., University Name, 2022',
        'achievements': achievements_text,
    }


def _get_template_config(template_name: str) -> Dict[str, str]:
    config_map = {
        "Classic": {"accent": "#2563eb", "heading": "#1d4ed8", "chip_bg": "#dbeafe", "chip_text": "#2563eb", "page_bg": "#f8fbff", "panel_bg": "#eef6ff", "border": "#bfdbfe"},
        "Modern": {"accent": "#3b82f6", "heading": "#1e40af", "chip_bg": "#dbeafe", "chip_text": "#2563eb", "page_bg": "#f8fbff", "panel_bg": "#edf5ff", "border": "#93c5fd"},
        "Minimal": {"accent": "#60a5fa", "heading": "#1d4ed8", "chip_bg": "#eff6ff", "chip_text": "#3b82f6", "page_bg": "#ffffff", "panel_bg": "#f8fbff", "border": "#bfdbfe"},
        "Elegant": {"accent": "#5b8cff", "heading": "#2c5282", "chip_bg": "#e0f2fe", "chip_text": "#2563eb", "page_bg": "#f7fbff", "panel_bg": "#eef8ff", "border": "#b7d8ff"},
        "Executive": {"accent": "#1d4ed8", "heading": "#1e3a8a", "chip_bg": "#dbeafe", "chip_text": "#1d4ed8", "page_bg": "#f8fbff", "panel_bg": "#eef6ff", "border": "#93c5fd"},
        "Creative": {"accent": "#38bdf8", "heading": "#075985", "chip_bg": "#e0f2fe", "chip_text": "#0284c7", "page_bg": "#f7fcff", "panel_bg": "#eef9ff", "border": "#bae6fd"},
        "Tech": {"accent": "#0f172a", "heading": "#111827", "chip_bg": "#e2e8f0", "chip_text": "#0f172a", "page_bg": "#f8fafc", "panel_bg": "#f1f5f9", "border": "#cbd5e1"},
        "Vibrant": {"accent": "#ec4899", "heading": "#be185d", "chip_bg": "#ffe4f1", "chip_text": "#db2777", "page_bg": "#fff7fb", "panel_bg": "#fff0f7", "border": "#f9a8d4"},
        "Editorial": {"accent": "#475569", "heading": "#0f172a", "chip_bg": "#f1f5f9", "chip_text": "#334155", "page_bg": "#fcfdff", "panel_bg": "#f8fafc", "border": "#e2e8f0"},
        "Contemporary": {"accent": "#14b8a6", "heading": "#0f766e", "chip_bg": "#ccfbf1", "chip_text": "#0f766e", "page_bg": "#f7fffd", "panel_bg": "#f1fdf9", "border": "#99f6e4"},
    }
    return config_map.get((template_name or "Classic").strip(), config_map["Classic"])


def generate_resume_text(profile: Dict[str, str]) -> str:
    name = (profile.get('name') or 'Your Name').strip() or 'Your Name'
    email = (profile.get('email') or '').strip()
    phone = (profile.get('phone') or '').strip()
    location = (profile.get('location') or '').strip()
    linkedin = (profile.get('linkedin') or '').strip()
    portfolio = (profile.get('portfolio') or '').strip()
    summary = (profile.get('summary') or 'Motivated professional with strong problem-solving skills and a passion for delivering impact.').strip()
    skills = _clean_list(profile.get('skills') or '') or ['Add your key skills']
    experience = (profile.get('experience') or 'Add your professional experience, achievements, and responsibilities.').strip()
    education = (profile.get('education') or 'Add your degree, school name, and graduation year.').strip()
    achievements = (profile.get('achievements') or 'Mention awards, certifications, or notable accomplishments.').strip()
    languages = _clean_list(profile.get('languages') or '')
    certifications = _clean_list(profile.get('certifications') or '')
    projects = (profile.get('projects') or '').strip()
    volunteer = (profile.get('volunteer') or '').strip()

    contact_parts = [email, phone, location]
    if linkedin:
        contact_parts.append(f"LinkedIn: {linkedin}")
    if portfolio:
        contact_parts.append(f"Portfolio: {portfolio}")
    contact_line = ' | '.join(part for part in contact_parts if part) or 'Add your contact details'
    
    skills_text = '\n'.join(f'- {skill}' for skill in skills)
    languages_text = '\n'.join(f'- {lang}' for lang in languages) if languages else ''
    certifications_text = '\n'.join(f'- {cert}' for cert in certifications) if certifications else ''
    projects_text = projects if projects else ''
    volunteer_text = volunteer if volunteer else ''

    sections = f"""{name}
{contact_line}

PROFESSIONAL SUMMARY
{summary}

SKILLS
{skills_text}
"""
    if languages:
        sections += f"""
LANGUAGES
{languages_text}
"""
    if certifications:
        sections += f"""
CERTIFICATIONS
{certifications_text}
"""
    
    sections += f"""
WORK EXPERIENCE
{experience}

EDUCATION
{education}
"""
    if projects:
        sections += f"""
PROJECTS
{projects_text}
"""
    
    sections += f"""
ACHIEVEMENTS
{achievements}
"""
    
    if volunteer:
        sections += f"""
VOLUNTEER WORK
{volunteer_text}
"""
    
    sections += """
TECHNICAL NOTES
- Use clear section headings
- Tailor keywords to each job description
- Keep formatting simple and ATS-friendly
"""
    return sections


def generate_resume_docx(profile: Dict[str, str], template: str = "Classic") -> bytes:
    document = Document()
    style = document.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)

    name = (profile.get('name') or 'Your Name').strip() or 'Your Name'
    email = (profile.get('email') or '').strip()
    phone = (profile.get('phone') or '').strip()
    location = (profile.get('location') or '').strip()
    summary = (profile.get('summary') or 'Motivated professional with strong problem-solving skills and a passion for delivering impact.').strip()
    skills = _clean_list(profile.get('skills') or '') or ['Add your key skills']
    experience = (profile.get('experience') or 'Add your professional experience, achievements, and responsibilities.').strip()
    education = (profile.get('education') or 'Add your degree, school name, and graduation year.').strip()
    achievements = (profile.get('achievements') or 'Mention awards, certifications, or notable accomplishments.').strip()

    config = _get_template_config(template)
    title = document.add_heading(name, level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT if template == 'Minimal' else WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(20)
    title.runs[0].font.bold = True
    title.runs[0].font.color.rgb = RGBColor.from_string(config['accent'].lstrip('#')) if len(config['accent']) == 7 else RGBColor(0, 0, 0)

    contact_para = document.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.LEFT if template == 'Minimal' else WD_ALIGN_PARAGRAPH.CENTER
    contact_text = ' | '.join(part for part in [email, phone, location] if part) or 'Add your contact details'
    contact_para.add_run(contact_text).italic = True

    document.add_paragraph()
    document.add_heading('Professional Summary', level=2)
    document.add_paragraph(summary)

    document.add_paragraph()
    document.add_heading('Skills', level=2)
    for skill in skills:
        document.add_paragraph(skill, style='List Bullet')

    document.add_paragraph()
    document.add_heading('Work Experience', level=2)
    for line in experience.split('\n'):
        if line.strip():
            document.add_paragraph(line.strip(), style='List Bullet')

    document.add_paragraph()
    document.add_heading('Education', level=2)
    document.add_paragraph(education)

    document.add_paragraph()
    document.add_heading('Achievements', level=2)
    document.add_paragraph(achievements)

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def render_resume_html(profile: Dict[str, str], template: str = "Classic") -> str:
    name = (profile.get('name') or 'Your Name').strip() or 'Your Name'
    email = (profile.get('email') or '').strip()
    phone = (profile.get('phone') or '').strip()
    location = (profile.get('location') or '').strip()
    linkedin = (profile.get('linkedin') or '').strip()
    portfolio = (profile.get('portfolio') or '').strip()
    summary = (profile.get('summary') or 'Motivated professional with strong problem-solving skills and a passion for delivering impact.').strip()
    skills = _clean_list(profile.get('skills') or '') or ['Add your key skills']
    experience = (profile.get('experience') or 'Add your professional experience, achievements, and responsibilities.').strip()
    education = (profile.get('education') or 'Add your degree, school name, and graduation year.').strip()
    achievements = (profile.get('achievements') or 'Mention awards, certifications, or notable accomplishments.').strip()
    languages = _clean_list(profile.get('languages') or '')
    certifications = _clean_list(profile.get('certifications') or '')
    projects = (profile.get('projects') or '').strip()
    volunteer = (profile.get('volunteer') or '').strip()

    config = _get_template_config(template)
    contact_parts = [email, phone, location]
    if linkedin:
        contact_parts.append(f"LinkedIn")
    if portfolio:
        contact_parts.append(f"Portfolio")
    contact = ' | '.join(part for part in contact_parts if part) or 'Add your contact details'
    
    experience_items = ''.join(f'<li style="margin-bottom:6px;">{html.escape(item.strip())}</li>' for item in experience.split('\n') if item.strip())
    education_items = ''.join(f'<li style="margin-bottom:6px;">{html.escape(item.strip())}</li>' for item in education.split('\n') if item.strip())
    achievement_items = ''.join(f'<li style="margin-bottom:6px;">{html.escape(item.strip())}</li>' for item in achievements.split('\n') if item.strip())
    project_items = ''.join(f'<li style="margin-bottom:6px;">{html.escape(item.strip())}</li>' for item in projects.split('\n') if item.strip())
    volunteer_items = ''.join(f'<li style="margin-bottom:6px;">{html.escape(item.strip())}</li>' for item in volunteer.split('\n') if item.strip())
    
    skill_items = ''.join(
        f'<span style="display:inline-block; padding:6px 10px; margin:4px 6px 4px 0; background:{config["chip_bg"]}; color:{config["chip_text"]}; border-radius:999px; font-size:0.9rem;">{html.escape(skill)}</span>'
        for skill in skills
    )
    language_items = ''.join(
        f'<span style="display:inline-block; padding:6px 10px; margin:4px 6px 4px 0; background:{config["chip_bg"]}; color:{config["chip_text"]}; border-radius:999px; font-size:0.9rem;">{html.escape(lang)}</span>'
        for lang in languages
    )
    certification_items = ''.join(
        f'<span style="display:inline-block; padding:6px 10px; margin:4px 6px 4px 0; background:{config["chip_bg"]}; color:{config["chip_text"]}; border-radius:999px; font-size:0.9rem;">{html.escape(cert)}</span>'
        for cert in certifications
    )

    if template == 'Tech':
        return f"""
<div style="font-family: 'Consolas', 'Courier New', monospace; color:#111827; line-height:1.5; background:linear-gradient(180deg, #ffffff 0%, #f8fafc 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(15,23,42,0.08);">
  <div style="background:linear-gradient(135deg, #0f172a 0%, #334155 100%); color:white; padding:20px 22px; border-radius:14px; margin-bottom:14px; box-shadow:0 10px 24px rgba(15,23,42,0.16);">
    <h2 style="margin:0 0 6px 0; font-size:26px; color:white; font-weight:800; letter-spacing:0.3px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#e2e8f0; font-size:0.95rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:2px solid {config['accent']}; color:{config['accent']};">PROFILE</h3>
    <p style="margin:6px 0 0 0; color:#334155;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:2px solid {config['accent']}; color:{config['accent']};">CORE SKILLS</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:2px solid {config['accent']}; color:{config['accent']};">EXPERIENCE</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{experience_items}</ul>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:2px solid {config['accent']}; color:{config['accent']};">EDUCATION</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{education_items}</ul>
  </div>
</div>
"""

    if template == 'Vibrant':
        return f"""
<div style="font-family: 'Segoe UI', Arial, sans-serif; color:#111827; line-height:1.5; background:linear-gradient(180deg, #fff7fb 0%, #ffffff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(236,72,153,0.08);">
  <div style="background:linear-gradient(135deg, {config['accent']} 0%, #f472b6 100%); color:white; padding:20px 22px; border-radius:16px; margin-bottom:14px; box-shadow:0 10px 24px rgba(219,39,119,0.16);">
    <h2 style="margin:0 0 6px 0; font-size:27px; color:white; font-weight:800;">{html.escape(name)}</h2>
    <p style="margin:0; color:rgba(255,255,255,0.95); font-size:0.95rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="border-bottom:3px solid {config['accent']}; color:{config['accent']};">ABOUT</h3>
    <p style="margin:6px 0 0 0; color:#475569;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="border-bottom:3px solid {config['accent']}; color:{config['accent']};">SKILLS</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="border-bottom:3px solid {config['accent']}; color:{config['accent']};">ACHIEVEMENTS</h3>
    <ul style="margin:6px 0 0 18px; color:#475569;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Editorial':
        return f"""
<div style="font-family: 'Georgia', serif; color:#111827; line-height:1.6; background:linear-gradient(180deg, #fcfdff 0%, #ffffff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(71,85,105,0.08);">
  <div style="border-left:5px solid {config['accent']}; padding:16px 18px; margin-bottom:14px; background:#f8fafc; border-radius:10px;">
    <h2 style="margin:0 0 6px 0; font-size:28px; color:{config['heading']}; font-weight:700; letter-spacing:-0.3px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#475569; font-size:0.95rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Professional Summary</h3>
    <p style="margin:6px 0 0 0; color:#334155;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Selected Skills</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Experience</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{experience_items}</ul>
  </div>
</div>
"""

    if template == 'Contemporary':
        return f"""
<div style="font-family: 'Segoe UI', Arial, sans-serif; color:#111827; line-height:1.5; background:linear-gradient(180deg, #f7fffd 0%, #ffffff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(20,184,166,0.08);">
  <div style="background:linear-gradient(135deg, #ffffff 0%, #f1fdf9 100%); border:1px solid #99f6e4; border-radius:16px; padding:18px 20px; margin-bottom:14px; box-shadow:0 10px 24px rgba(20,184,166,0.10);">
    <h2 style="margin:0 0 6px 0; font-size:27px; color:{config['heading']}; font-weight:800; letter-spacing:-0.3px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#475569; font-size:0.95rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0;">PROFILE</h3>
    <p style="margin:6px 0 0 0; color:#334155;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0;">SKILLS</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:4px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0;">HIGHLIGHTS</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Modern':
        return f"""
<div style="font-family: 'Segoe UI', Arial, sans-serif; color:#111827; line-height:1.5; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="background:linear-gradient(135deg, #ffffff 0%, {config['panel_bg']} 100%); border:1px solid {config['border']}; border-left:5px solid {config['accent']}; padding:18px 20px; border-radius:14px; margin-bottom:14px; box-shadow:0 10px 24px rgba(37,99,235,0.10), 0 0 0 1px rgba(96,165,250,0.08) inset;">
    <h2 style="margin:0 0 6px 0; font-size:27px; color:{config['heading']}; font-weight:800; letter-spacing:-0.3px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#475569; font-size:0.98rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1.5px solid {config['accent']}; color:{config['accent']};">Professional Summary</h3>
    <p style="margin:6px 0 0 0; color:#334155;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1.5px solid {config['accent']}; color:{config['accent']};">Skills</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1.5px solid {config['accent']}; color:{config['accent']};">Work Experience</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{experience_items}</ul>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1.5px solid {config['accent']}; color:{config['accent']};">Education</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{education_items}</ul>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1.5px solid {config['accent']}; color:{config['accent']};">Achievements</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Minimal':
        return f"""
<div style="font-family: 'Segoe UI', Arial, sans-serif; color:#111827; line-height:1.5; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="padding:14px 16px; margin-bottom:12px; border:1px solid #dbeafe; border-radius:14px; background:linear-gradient(135deg, #ffffff 0%, #f7fbff 100%); box-shadow:0 6px 16px rgba(37,99,235,0.06);">
    <h2 style="margin:0 0 4px 0; font-size:24px; color:{config['heading']}; font-weight:700; letter-spacing:-0.2px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#475569; font-size:0.95rem;">{html.escape(contact)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1px solid #cbd5e1; color:{config['accent']};">Professional Summary</h3>
    <p style="margin:6px 0 0 0; color:#334155;">{html.escape(summary)}</p>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1px solid #cbd5e1; color:{config['accent']};">Skills</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1px solid #cbd5e1; color:{config['accent']};">Work Experience</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{experience_items}</ul>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1px solid #cbd5e1; color:{config['accent']};">Education</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{education_items}</ul>
  </div>
  <div class="content-block" style="padding:3px 0;">
    <h3 class="section-title" style="border-bottom:1px solid #cbd5e1; color:{config['accent']};">Achievements</h3>
    <ul style="margin:6px 0 0 18px; color:#334155;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Classic':
        return f"""
<div style="font-family: 'Calibri', serif; color:#1a1a1a; line-height:1.6; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="background:linear-gradient(135deg, #f8fbff 0%, #eef6ff 100%); border:1px solid #dbeafe; border-radius:16px; padding:14px 16px; margin-bottom:16px; box-shadow:0 8px 18px rgba(37,99,235,0.08);">
    <h2 style="margin:0; font-size:28px; color:{config['heading']}; font-weight:700; text-transform:uppercase; letter-spacing:0.4px;">{html.escape(name)}</h2>
    <p style="margin:4px 0 0 0; color:#555555; font-size:0.96rem;">{html.escape(contact)}</p>
  </div>

  <div class="content-block" style="margin-bottom:12px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Professional Summary</h3>
    <p style="margin:6px 0 0 0; color:#333333; font-size:0.96rem; line-height:1.5;">{html.escape(summary)}</p>
  </div>

  <div class="content-block" style="margin-bottom:12px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Core Skills</h3>
    <div style="margin-top:6px;">{skill_items}</div>
  </div>

  <div class="content-block" style="margin-bottom:12px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Professional Experience</h3>
    <ul style="margin:6px 0 0 16px; color:#333333; padding-left:0;">{experience_items}</ul>
  </div>

  <div class="content-block" style="margin-bottom:12px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Education</h3>
    <ul style="margin:6px 0 0 16px; color:#333333; padding-left:0;">{education_items}</ul>
  </div>

  <div class="content-block">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:2px solid {config['accent']}; margin:0 0 6px 0; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:1px;">Achievements</h3>
    <ul style="margin:6px 0 0 16px; color:#333333; padding-left:0;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Elegant':
        return f"""
<div style="font-family: 'Georgia', serif; color:#2d2d2d; line-height:1.7; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="background: linear-gradient(135deg, {config['panel_bg']} 0%, #ffffff 100%); border-left:6px solid {config['accent']}; padding:20px 22px; margin-bottom:18px; box-shadow: 0 8px 20px rgba(59,130,246,0.12), 0 0 0 1px rgba(59,130,246,0.06) inset;">
    <h2 style="margin:0 0 8px 0; font-size:29px; color:{config['heading']}; font-weight:700; letter-spacing:-0.5px;">{html.escape(name)}</h2>
    <p style="margin:0; color:#666666; font-size:0.97rem; font-style:italic;">{html.escape(contact)}</p>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-left:4px solid {config['accent']}; padding-left:10px; margin:0 0 8px 0; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:0.8px;">Professional Summary</h3>
    <p style="margin:0; padding:0 0 0 14px; color:#444444; font-size:0.97rem; line-height:1.6;">{html.escape(summary)}</p>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-left:4px solid {config['accent']}; padding-left:10px; margin:0 0 8px 0; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:0.8px;">Core Competencies</h3>
    <div style="margin:0; padding:0 0 0 14px;">{skill_items}</div>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-left:4px solid {config['accent']}; padding-left:10px; margin:0 0 8px 0; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:0.8px;">Career History</h3>
    <ul style="margin:0; padding:0 0 0 30px; color:#444444;">{experience_items}</ul>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-left:4px solid {config['accent']}; padding-left:10px; margin:0 0 8px 0; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:0.8px;">Education</h3>
    <ul style="margin:0; padding:0 0 0 30px; color:#444444;">{education_items}</ul>
  </div>

  <div class="content-block" style="padding:8px 0;">
    <h3 class="section-title" style="color:{config['accent']}; border-left:4px solid {config['accent']}; padding-left:10px; margin:0 0 8px 0; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:0.8px;">Achievements & Recognition</h3>
    <ul style="margin:0; padding:0 0 0 30px; color:#444444;">{achievement_items}</ul>
  </div>
</div>
"""

    if template == 'Executive':
        return f"""
<div style="font-family: 'Arial', sans-serif; color:#1f1f1f; line-height:1.6; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="background:linear-gradient(135deg, {config['accent']} 0%, #60a5fa 100%); color:white; padding:24px 20px; margin:-4px -4px 18px -4px; border-radius:16px; box-shadow:0 10px 24px rgba(37,99,235,0.16);">
    <h2 style="margin:0 0 4px 0; font-size:28px; color:white; font-weight:900; letter-spacing:-0.5px;">{html.escape(name)}</h2>
    <p style="margin:0; color:rgba(255,255,255,0.9); font-size:0.95rem;">{html.escape(contact)}</p>
  </div>

  <div class="content-block" style="margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px solid {config['accent']}; margin:0 0 8px 0; padding-bottom:4px; font-size:12px; font-weight:900; text-transform:uppercase; letter-spacing:1.5px;">EXECUTIVE PROFILE</h3>
    <p style="margin:0; color:#333333; font-size:0.97rem; line-height:1.6;">{html.escape(summary)}</p>
  </div>

  <div class="content-block" style="margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px solid {config['accent']}; margin:0 0 8px 0; padding-bottom:4px; font-size:12px; font-weight:900; text-transform:uppercase; letter-spacing:1.5px;">KEY COMPETENCIES</h3>
    <div style="margin:0;">{skill_items}</div>
  </div>

  <div class="content-block" style="margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px solid {config['accent']}; margin:0 0 8px 0; padding-bottom:4px; font-size:12px; font-weight:900; text-transform:uppercase; letter-spacing:1.5px;">PROFESSIONAL HISTORY</h3>
    <ul style="margin:0; padding:0 0 0 18px; color:#333333;">{experience_items}</ul>
  </div>

  <div class="content-block" style="margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px solid {config['accent']}; margin:0 0 8px 0; padding-bottom:4px; font-size:12px; font-weight:900; text-transform:uppercase; letter-spacing:1.5px;">EDUCATION & CREDENTIALS</h3>
    <ul style="margin:0; padding:0 0 0 18px; color:#333333;">{education_items}</ul>
  </div>

  <div class="content-block">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px solid {config['accent']}; margin:0 0 8px 0; padding-bottom:4px; font-size:12px; font-weight:900; text-transform:uppercase; letter-spacing:1.5px;">AWARDS & RECOGNITION</h3>
    <ul style="margin:0; padding:0 0 0 18px; color:#333333;">{achievement_items}</ul>
  </div>
</div>
"""

    # Creative template as default
    return f"""
<div style="font-family: 'Segoe UI', Arial, sans-serif; color:#111827; line-height:1.5; background:linear-gradient(180deg, #ffffff 0%, #f9fcff 100%); padding:12px 12px 6px 12px; border-radius:18px; box-shadow:0 10px 28px rgba(59,130,246,0.08);">
  <div style="background: linear-gradient(135deg, {config['accent']} 0%, #f8fbff 100%); border-radius:16px; padding:24px; margin-bottom:18px; box-shadow: 0 10px 28px rgba(59,130,246,0.16), 0 0 0 1px rgba(96,165,250,0.08) inset;">
    <h2 style="margin:0 0 8px 0; font-size:28px; color:white; font-weight:800; text-shadow: 0 2px 4px rgba(0,0,0,0.1);">{html.escape(name)}</h2>
    <p style="margin:0; color:rgba(255,255,255,0.95); font-size:0.98rem; font-weight:500;">{html.escape(contact)}</p>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px dashed {config['accent']}; margin:0 0 8px 0; font-size:13px; font-weight:800; text-transform:uppercase;">About</h3>
    <p style="margin:0; color:#334155; font-size:0.97rem; line-height:1.6; padding:0 4px;">{html.escape(summary)}</p>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px dashed {config['accent']}; margin:0 0 8px 0; font-size:13px; font-weight:800; text-transform:uppercase;">Skills & Expertise</h3>
    <div style="margin:0; padding:4px 0;">{skill_items}</div>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px dashed {config['accent']}; margin:0 0 8px 0; font-size:13px; font-weight:800; text-transform:uppercase;">Experience</h3>
    <ul style="margin:0; padding:0 0 0 20px; color:#334155;">{experience_items}</ul>
  </div>

  <div class="content-block" style="padding:8px 0; margin-bottom:14px;">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px dashed {config['accent']}; margin:0 0 8px 0; font-size:13px; font-weight:800; text-transform:uppercase;">Education</h3>
    <ul style="margin:0; padding:0 0 0 20px; color:#334155;">{education_items}</ul>
  </div>

  <div class="content-block">
    <h3 class="section-title" style="color:{config['accent']}; border-bottom:3px dashed {config['accent']}; margin:0 0 8px 0; font-size:13px; font-weight:800; text-transform:uppercase;">Highlights</h3>
    <ul style="margin:0; padding:0 0 0 20px; color:#334155;">{achievement_items}</ul>
  </div>
</div>
"""


st.set_page_config(page_title="ATS Checker", page_icon="📄", layout="centered")

st.markdown(
    """
    <style>
    .hero-shell {
        background: linear-gradient(135deg, #060816 0%, #14213d 32%, #24406f 72%, #5b21b6 100%);
        border-radius: 28px;
        padding: 34px 30px;
        margin-bottom: 20px;
        color: white;
        box-shadow: 0 20px 50px rgba(2, 6, 23, 0.35);
        border: 1px solid rgba(255,255,255,0.16);
    }
    .builder-shell {
        background: linear-gradient(180deg, #0f172a 0%, #111827 100%);
        border: 1px solid #334155;
        border-radius: 22px;
        padding: 16px;
        margin-bottom: 14px;
        box-shadow: 0 12px 28px rgba(2, 6, 23, 0.22);
    }
    .builder-hero {
        background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
        border-radius: 18px;
        padding: 16px 18px;
        color: white;
        box-shadow: inset 0 1px 0 rgba(255,255,255,0.08);
    }
    .builder-hero h3 {
        margin: 0 0 4px 0;
        font-size: 1.12rem;
        font-weight: 800;
        color: #f8fafc;
    }
    .builder-hero p {
        margin: 0;
        color: #cbd5e1;
        font-size: 0.93rem;
        line-height: 1.55;
    }
    .builder-card {
        background: linear-gradient(135deg, #111827 0%, #1f2937 45%, #312e81 100%);
        border: 1px solid rgba(255,255,255,0.12);
        border-left: 4px solid #8b5cf6;
        border-radius: 14px;
        padding: 12px 14px;
        margin: 10px 0 12px 0;
        box-shadow: 0 10px 22px rgba(15, 23, 42, 0.16);
    }
    .builder-card h4 {
        margin: 0;
        color: #f8fafc;
        font-size: 0.98rem;
        font-weight: 800;
    }
    .template-chip {
        display: inline-block;
        padding: 6px 10px;
        border-radius: 999px;
        background: linear-gradient(90deg, #dbeafe 0%, #ede9fe 100%);
        color: #4c1d95;
        font-size: 0.8rem;
        font-weight: 700;
        margin-top: 6px;
        border: 1px solid rgba(109, 40, 217, 0.16);
    }
    .preview-shell {
        background: linear-gradient(135deg, #fdf2f8 0%, #fff7ed 100%);
        border: 1px solid #fecdd3;
        border-radius: 16px;
        padding: 12px 14px;
        margin-bottom: 12px;
        box-shadow: 0 10px 24px rgba(236, 72, 153, 0.08);
    }
    .hero-title {
        font-size: 2.4rem;
        font-weight: 900;
        margin: 0 0 12px 0;
        letter-spacing: -0.02em;
    }
    .hero-sub {
        font-size: 1.05rem;
        line-height: 1.7;
        color: #f5f0ff;
        margin: 0;
        font-weight: 500;
    }
    .pill {
        display: inline-block;
        background: rgba(255,255,255,0.16);
        border: 1px solid rgba(255,255,255,0.34);
        padding: 8px 14px;
        border-radius: 999px;
        font-size: 0.75rem;
        margin-bottom: 12px;
        font-weight: 800;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        backdrop-filter: blur(8px);
    }
    .tile {
        background: linear-gradient(135deg, #f7fbff 0%, #eef6ff 50%, #e8f2ff 100%);
        border: 1px solid #c7d9ff;
        border-radius: 22px;
        padding: 22px;
        height: 100%;
        box-shadow: 0 14px 28px rgba(30, 64, 175, 0.12), 0 0 0 1px rgba(96, 165, 250, 0.08) inset;
        transition: all 0.3s ease;
    }
    .tile:hover {
        transform: translateY(-4px);
        box-shadow: 0 18px 40px rgba(37, 99, 235, 0.16), 0 0 0 1px rgba(96, 165, 250, 0.12) inset;
    }
    .tile h4 {
        margin: 0 0 8px 0;
        font-size: 1.1rem;
        color: #1e3a8a;
        font-weight: 700;
    }
    .tile p {
        margin: 0;
        color: #475569;
        line-height: 1.5;
        font-size: 0.98rem;
        font-weight: 500;
    }
    .resume-page {
        max-width: 900px;
        margin: 8px auto 0 auto;
        padding: 24px 24px;
        border: 1px solid #dbeafe;
        border-radius: 24px;
        background: linear-gradient(145deg, #ffffff 0%, #f9fcff 48%, #f2f8ff 100%);
        box-shadow: 0 18px 40px rgba(59, 130, 246, 0.14);
        min-height: 900px;
        position: relative;
        overflow: hidden;
    }
    .resume-page::before {
        content: "";
        position: absolute;
        inset: 0;
        background: radial-gradient(circle at top right, rgba(99, 102, 241, 0.12), transparent 24%);
        pointer-events: none;
    }
    .result-shell {
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 45%, #312e81 100%);
        border: 1px solid rgba(255,255,255,0.14);
        border-radius: 18px;
        padding: 14px 16px;
        margin-bottom: 12px;
        box-shadow: 0 12px 28px rgba(2, 6, 23, 0.22);
    }
    .result-title {
        font-size: 1.08rem;
        font-weight: 800;
        color: #f8fafc;
        margin-bottom: 3px;
    }
    .result-sub {
        color: #cbd5e1;
        margin: 0;
        line-height: 1.4;
        font-size: 0.92rem;
    }
    .resume-page .section-title {
        margin: 8px 0 4px 0;
        font-size: 13px;
        font-weight: 800;
        color: #2563eb;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        padding-bottom: 3px;
        border-bottom: 1.8px solid #93c5fd;
    }
    .resume-page .divider {
        border: 0;
        border-top: 1px solid #dbeafe;
        margin: 6px 0 8px 0;
    }
    .resume-page .content-block {
        margin-bottom: 4px;
    }
    .stButton > button {
        background: linear-gradient(90deg, #7c3aed 0%, #8b5cf6 50%, #a78bfa 100%);
        color: white;
        border: none;
        border-radius: 999px;
        padding: 0.6rem 1.2rem;
        font-weight: 700;
        box-shadow: 0 10px 26px rgba(124, 58, 237, 0.28);
        font-size: 0.95rem;
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }
    .stButton > button:hover {
        transform: translateY(-2px);
        filter: brightness(1.06);
        box-shadow: 0 12px 30px rgba(124, 58, 237, 0.36);
    }
    .stTextInput > div > div > input, .stTextArea > div > div > textarea {
        border-radius: 10px !important;
        border: 1.5px solid #475569 !important;
        background: #0f172a !important;
        color: #f8fafc !important;
        box-shadow: inset 0 1px 2px rgba(15, 23, 42, 0.16) !important;
    }
    .stTextInput > div > div > input:focus, .stTextArea > div > div > textarea:focus {
        border-color: #8b5cf6 !important;
        box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.16) !important;
        background: #111827 !important;
    }
    form {
        padding: 20px;
        background: linear-gradient(180deg, #111827 0%, #1f2937 100%);
        border-radius: 16px;
        border: 1px solid #374151;
    }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0f172a 0%, #111827 100%);
        border-right: 1px solid #334155;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="hero-shell">
        <div class="pill">AI-powered resume optimization</div>
        <h1 class="hero-title">📄 ATS Resume Checker</h1>
        <p class="hero-sub">Turn your resume into a stronger match for your target role with smart ATS insights, keyword guidance, and an elegant resume builder.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

col1, col2, col3 = st.columns(3)
with col1:
    st.markdown(
        """
        <div class="tile">
            <h4>⚡ Smart ATS scoring</h4>
            <p>Measure how closely your resume aligns with a job description.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col2:
    st.markdown(
        """
        <div class="tile">
            <h4>🧠 Keyword suggestions</h4>
            <p>Find missing terms and learn how to improve weak sections.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col3:
    st.markdown(
        """
        <div class="tile">
            <h4>📥 Easy export</h4>
            <p>Download a polished Word resume and a clear ATS report in one step.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with st.sidebar:
    st.header("How it works")
    st.markdown("- Upload a resume and compare it with a job description")
    st.markdown("- Build a clean resume draft from your details")
    st.markdown("- Reuse the generated resume for ATS scoring")

    st.header("Try with sample data")
    if st.button("Load sample resume and job description"):
        try:
            resume_text, jd_text = load_sample_data()
            st.session_state.resume_text = resume_text
            st.session_state.jd_text = jd_text
            st.success("Sample resume and job description loaded.")
        except FileNotFoundError as exc:
            st.error(str(exc))

page = st.radio("Navigate", ["ATS Score Checker", "Build Your Resume"], horizontal=True)

if page == "ATS Score Checker":
    st.subheader("ATS Score Checker")
    resume_file = st.file_uploader("Upload your resume", type=["pdf", "docx", "txt"])
    job_role = st.selectbox(
        "Select job role",
        ["Software Engineer", "Data Analyst", "Data Scientist", "Developer", "Other"],
        index=0
    )
    jd_text = st.text_area(
        "Paste the job description",
        height=220,
        placeholder="Example: We are looking for a Python developer with experience in Flask, APIs, SQL, and data analysis."
    )

    if 'resume_text' in st.session_state:
        st.info("A resume draft or sample data is loaded. You can review it below and run the checker.")

    if st.button("Check ATS Score"):
        if resume_file is None:
            st.error("Please upload a resume file first.")
        elif not jd_text.strip():
            st.error("Please paste a job description.")
        else:
            try:
                if 'resume_text' in st.session_state and not resume_file:
                    resume_text = st.session_state.resume_text
                else:
                    resume_text = extract_text_from_resume(resume_file)
                score, matched, missing, recommendations = calculate_score(resume_text, jd_text)

                st.success(f"Estimated ATS score: {score}%")

                st.subheader("Keyword match summary")
                st.write(f"Matched keywords: {len(matched)}")
                st.write(f"Missing keywords: {len(missing)}")

                strong_matches = [word for word in matched if len(word) > 3]
                weak_matches = [word for word in missing if len(word) > 3][:8]

                col1, col2 = st.columns(2)
                with col1:
                    st.subheader("Matched keywords")
                    if matched:
                        st.write(", ".join(matched))
                    else:
                        st.info("No strong keyword overlap found.")

                with col2:
                    st.subheader("Missing keywords")
                    if missing:
                        st.write(", ".join(missing[:20]))
                    else:
                        st.info("No obvious missing keywords.")

                st.subheader("Strong vs weak match")
                st.write("Strong match keywords:")
                st.write(", ".join(strong_matches[:10]) if strong_matches else "No strong keyword matches yet.")
                st.write("Weak match keywords to improve:")
                st.write(", ".join(weak_matches) if weak_matches else "No major keyword gaps detected.")

                st.subheader("Suggested improvements")
                if missing:
                    st.write("Add these keywords naturally to your resume:")
                    st.write(", ".join(missing[:10]))
                else:
                    st.write("Your resume already covers the main keywords from this job description.")

                st.subheader("How to improve each weak keyword")
                for keyword in missing[:10]:
                    st.write(f"- {keyword}: add it to your skills section, summary, or recent experience bullet points.")

                st.subheader("Recommendations")
                for item in recommendations:
                    st.write(f"- {item}")

                report_text = f"""ATS Resume Report\n=================\nJob role: {job_role}\nEstimated ATS score: {score}%\n\nMatched keywords: {', '.join(matched) if matched else 'None'}\n\nMissing keywords: {', '.join(missing[:20]) if missing else 'None'}\n\nRecommendations:\n""" + "\n".join(f"- {item}" for item in recommendations)
                st.download_button(
                    "Download ATS report",
                    data=report_text,
                    file_name="ats_report.txt",
                    mime="text/plain"
                )

                st.caption("This score is a simple heuristic and is meant for guidance, not a final ATS decision.")
            except Exception as exc:
                st.error(f"An error occurred: {exc}")

else:
    st.subheader("Build Your Resume")
    st.write("Fill in your details to generate a basic ATS-friendly resume draft.")

    if 'resume_builder_step' not in st.session_state:
        st.session_state.resume_builder_step = 'form'
    if 'resume_template' not in st.session_state:
        st.session_state.resume_template = 'Classic'

    st.subheader("Choose a resume format")
    st.caption("Select a style that fits your preference.")

    template_rows = [TEMPLATE_OPTIONS[i:i+3] for i in range(0, len(TEMPLATE_OPTIONS), 3)]
    for row_templates in template_rows:
        cols = st.columns(3)
        for col, template in zip(cols, row_templates):
            with col:
                is_selected = st.session_state.resume_template == template
                button_label = f"{'●' if is_selected else '○'} {template}"
                if st.button(button_label, key=f"template_{template}", use_container_width=True):
                    st.session_state.resume_template = template
                    st.rerun()

    st.caption(f"Current format: {st.session_state.resume_template}")

    with st.expander("Generate with AI Assistant", expanded=True):
        st.caption("Create a polished resume draft locally from your target role and job description. No API key is needed.")
        ai_role = st.text_input("Target role", value=st.session_state.get('ai_target_role', ''))
        ai_experience_level = st.selectbox(
            "Experience level",
            ["Entry-level", "Mid-level", "Senior", "Lead", "Other"],
            index=["Entry-level", "Mid-level", "Senior", "Lead", "Other"].index(st.session_state.get('ai_experience_level', 'Mid-level')),
        )
        ai_job_description = st.text_area("Job description (optional)", height=100, value=st.session_state.get('ai_job_description', ''))
        if st.button("Generate with AI"):
            try:
                profile = generate_resume_with_ai(
                    target_role=ai_role,
                    job_description=ai_job_description,
                    experience_level=ai_experience_level,
                )
                st.session_state.ai_target_role = ai_role
                st.session_state.ai_job_description = ai_job_description
                st.session_state.ai_experience_level = ai_experience_level
                st.session_state.ai_generated_profile = profile
                st.success("AI draft created. Review the details below and generate your resume.")
                st.rerun()
            except Exception as exc:
                st.error(f"AI generation failed: {exc}")

    if st.session_state.resume_builder_step == 'form':
        ai_profile = st.session_state.get('ai_generated_profile') or {}
        with st.form("resume_builder_form"):
            st.markdown(
                """
                <div class="builder-shell">
                    <div class="builder-hero">
                        <h3>✨ Build an impressive resume</h3>
                        <p>Fill in your details and generate a polished, modern resume draft that feels professional and premium.</p>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            st.markdown("<div class='builder-card'><h4>👤 Contact Information</h4></div>", unsafe_allow_html=True)
            name = st.text_input("Full name", value=ai_profile.get('name', ''))
            email = st.text_input("Email", value=ai_profile.get('email', ''))
            phone = st.text_input("Phone", value=ai_profile.get('phone', ''))
            location = st.text_input("Location", value=ai_profile.get('location', ''))
            linkedin = st.text_input("LinkedIn profile URL (optional)", value=ai_profile.get('linkedin', ''), placeholder="https://linkedin.com/in/yourprofile")
            portfolio = st.text_input("Portfolio/Website URL (optional)", value=ai_profile.get('portfolio', ''), placeholder="https://yourportfolio.com")

            st.markdown("<div class='builder-card'><h4>📝 Professional Summary</h4></div>", unsafe_allow_html=True)
            summary = st.text_area("Professional summary", height=100, value=ai_profile.get('summary', ''), placeholder="Describe your background and strengths")

            st.markdown("<div class='builder-card'><h4>💼 Work Experience</h4></div>", unsafe_allow_html=True)
            experience = st.text_area("Work experience", height=120, value=ai_profile.get('experience', ''), placeholder="Add your recent roles and achievements")

            st.markdown("<div class='builder-card'><h4>🎓 Education</h4></div>", unsafe_allow_html=True)
            education = st.text_area("Education", height=100, value=ai_profile.get('education', ''), placeholder="Degree, school, graduation year")

            st.markdown("<div class='builder-card'><h4>🛠️ Skills</h4></div>", unsafe_allow_html=True)
            skills = st.text_input("Skills (comma separated)", value=ai_profile.get('skills', ''), placeholder="Python, SQL, Flask, Data Analysis, Machine Learning")

            st.markdown("<div class='builder-card'><h4>🌍 Languages</h4></div>", unsafe_allow_html=True)
            languages = st.text_input("Languages (comma separated)", value=ai_profile.get('languages', ''), placeholder="English, Spanish, French")

            st.markdown("<div class='builder-card'><h4>📜 Certifications</h4></div>", unsafe_allow_html=True)
            certifications = st.text_input("Certifications (comma separated)", value=ai_profile.get('certifications', ''), placeholder="AWS Certified, Google Analytics")

            st.markdown("<div class='builder-card'><h4>🏆 Projects</h4></div>", unsafe_allow_html=True)
            projects = st.text_area("Notable projects", height=80, value=ai_profile.get('projects', ''), placeholder="Describe your key projects and achievements")

            st.markdown("<div class='builder-card'><h4>🤝 Volunteer Work</h4></div>", unsafe_allow_html=True)
            volunteer = st.text_area("Volunteer experience", height=80, value=ai_profile.get('volunteer', ''), placeholder="Community service, mentoring, etc.")

            st.markdown("<div class='builder-card'><h4>🎖️ Awards & Achievements</h4></div>", unsafe_allow_html=True)
            achievements = st.text_area("Awards & achievements", height=100, value=ai_profile.get('achievements', ''), placeholder="Awards, recognitions, achievements")

            submitted = st.form_submit_button("Generate Resume", use_container_width=True)

            if submitted:
                profile = {
                    "name": name,
                    "email": email,
                    "phone": phone,
                    "location": location,
                    "linkedin": linkedin,
                    "portfolio": portfolio,
                    "summary": summary,
                    "skills": skills,
                    "experience": experience,
                    "education": education,
                    "achievements": achievements,
                    "languages": languages,
                    "certifications": certifications,
                    "projects": projects,
                    "volunteer": volunteer,
                    "template": st.session_state.resume_template,
                }
                draft = generate_resume_text(profile)
                docx_bytes = generate_resume_docx(profile, template=profile['template'])
                st.session_state.generated_resume = draft
                st.session_state.generated_resume_docx = docx_bytes
                st.session_state.generated_resume_html = render_resume_html(profile, template=profile['template'])
                st.session_state.generated_resume_profile = profile
                st.session_state.resume_builder_step = 'result'
                st.rerun()

    if st.session_state.resume_builder_step == 'result':
        profile = dict(st.session_state.get('generated_resume_profile', {}))
        profile['template'] = st.session_state.get('resume_template', 'Classic')
        st.session_state.generated_resume_html = render_resume_html(profile, template=profile['template'])
        st.session_state.generated_resume_docx = generate_resume_docx(profile, template=profile['template'])
        st.session_state.generated_resume_profile = profile
        st.markdown(
            """
            <div class="result-shell">
                <div class="result-title">✨ Your resume is ready</div>
                <p class="result-sub">A polished, professional resume page has been generated for you. You can review it here, print it, or download it directly to your device.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            """
            <div class="preview-shell">
                <div class="template-chip">Premium preview</div>
                <p style="margin: 6px 0 0 0; color: #7c2d12; font-size: 0.92rem; line-height: 1.5;">Your generated resume now uses a more refined layout with stronger visual hierarchy and a more impressive presentation.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(f"<div class='resume-page'>{st.session_state.generated_resume_html}</div>", unsafe_allow_html=True)
        st.download_button(
            "Download Your Resume",
            data=st.session_state.generated_resume_docx,
            file_name="generated_resume.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            help="Saves the generated resume as a Word file to your device storage."
        )
        if st.button("Back to Edit"):
            st.session_state.resume_builder_step = 'form'
            st.rerun()

    if 'generated_resume' in st.session_state and st.session_state.resume_builder_step != 'result':
        if st.button("Use this generated resume for ATS check"):
            st.session_state.resume_text = st.session_state.generated_resume
            st.info("Generated resume loaded. You can now use it in the ATS checker page.")
