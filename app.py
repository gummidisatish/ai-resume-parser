import streamlit as st
import fitz  # PyMuPDF
import docx
import re
import html


st.set_page_config(
    page_title="AI Resume Parser",
    page_icon="📄",
    layout="wide"
)


# -------------------- SESSION STATE --------------------
if "job_description" not in st.session_state:
    st.session_state.job_description = ""

if "chat_messages" not in st.session_state:
    st.session_state.chat_messages = [
        {
            "role": "assistant",
            "content": "Hi! I am your Resume Assistant. Upload a resume and ask me anything about the analysis."
        }
    ]


# -------------------- CUSTOM CSS --------------------
st.markdown("""
<style>
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }

    .hero-box {
        background: linear-gradient(135deg, #020617, #1d4ed8, #7c3aed);
        padding: 38px;
        border-radius: 26px;
        color: white;
        text-align: center;
        margin-bottom: 25px;
        box-shadow: 0 12px 34px rgba(15, 23, 42, 0.28);
    }

    .hero-box h1 {
        font-size: 46px;
        margin-bottom: 8px;
    }

    .hero-box p {
        font-size: 18px;
        opacity: 0.95;
    }

    .landing-card {
        background: white;
        padding: 24px;
        border-radius: 20px;
        box-shadow: 0 6px 20px rgba(0,0,0,0.08);
        border: 1px solid #e5e7eb;
        min-height: 180px;
        margin-bottom: 18px;
    }

    .landing-card h3 {
        color: #111827;
        margin-bottom: 10px;
    }

    .landing-card p {
        color: #4b5563;
        font-size: 15px;
        line-height: 1.6;
    }

    .metric-card {
        background: white;
        padding: 22px;
        border-radius: 18px;
        box-shadow: 0 5px 18px rgba(0,0,0,0.08);
        border: 1px solid #e5e7eb;
        text-align: center;
        margin-bottom: 15px;
    }

    .metric-card h3 {
        margin-bottom: 5px;
        color: #111827;
        font-size: 17px;
    }

    .metric-card p {
        font-size: 28px;
        font-weight: 800;
        color: #2563eb;
        margin: 0;
    }

    .info-card {
        background-color: white;
        padding: 22px;
        border-radius: 16px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.08);
        margin-bottom: 18px;
        border-left: 5px solid #2563eb;
    }

    .section-card {
        background-color: white;
        padding: 24px;
        border-radius: 18px;
        box-shadow: 0 5px 18px rgba(0,0,0,0.08);
        margin-top: 18px;
        margin-bottom: 18px;
        border: 1px solid #e5e7eb;
    }

    .score-card {
        background: linear-gradient(135deg, #eef2ff, #f5f3ff);
        padding: 25px;
        border-radius: 18px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.08);
        margin-top: 20px;
        border: 1px solid #ddd6fe;
    }

    .resume-skill-badge {
        display: inline-block;
        background-color: #e0ecff;
        color: #1d4ed8;
        padding: 7px 12px;
        margin: 5px;
        border-radius: 20px;
        font-size: 14px;
        font-weight: 600;
    }

    .present-badge {
        display: inline-block;
        background-color: #dcfce7;
        color: #166534;
        padding: 8px 13px;
        margin: 5px;
        border-radius: 20px;
        font-size: 14px;
        font-weight: 700;
        border: 1px solid #86efac;
    }

    .absent-badge {
        display: inline-block;
        background-color: #fee2e2;
        color: #991b1b;
        padding: 8px 13px;
        margin: 5px;
        border-radius: 20px;
        font-size: 14px;
        font-weight: 700;
        border: 1px solid #fca5a5;
    }

    .ats-pass {
        background-color: #ecfdf5;
        color: #065f46;
        padding: 14px 16px;
        border-radius: 12px;
        border-left: 5px solid #10b981;
        margin-bottom: 10px;
        font-weight: 600;
    }

    .ats-fail {
        background-color: #fff1f2;
        color: #9f1239;
        padding: 14px 16px;
        border-radius: 12px;
        border-left: 5px solid #e11d48;
        margin-bottom: 10px;
        font-weight: 600;
    }

    .tip-box {
        background-color: #f8fafc;
        padding: 14px 16px;
        border-radius: 12px;
        border-left: 4px solid #7c3aed;
        margin-bottom: 10px;
        font-size: 15px;
    }

    .question-box {
        background-color: #f9fafb;
        padding: 13px 15px;
        border-radius: 12px;
        border-left: 4px solid #2563eb;
        margin-bottom: 10px;
        font-size: 15px;
    }

    .pitch-box {
        background: linear-gradient(135deg, #ecfeff, #eef2ff);
        padding: 20px;
        border-radius: 16px;
        border: 1px solid #bae6fd;
        font-size: 16px;
        line-height: 1.7;
    }

    .red-flag-box {
        background-color: #fff7ed;
        color: #9a3412;
        padding: 14px 16px;
        border-radius: 12px;
        border-left: 5px solid #f97316;
        margin-bottom: 10px;
        font-weight: 600;
    }

    .chatbot-help-box {
        background: linear-gradient(135deg, #f8fafc, #eef2ff);
        padding: 18px;
        border-radius: 16px;
        border: 1px solid #c7d2fe;
        margin-bottom: 16px;
    }

    .chatbot-help-box h3 {
        margin-bottom: 8px;
        color: #1e3a8a;
    }

    .chatbot-help-box p {
        color: #475569;
        margin-bottom: 0;
    }

    .footer-box {
        text-align: center;
        color: #6b7280;
        margin-top: 35px;
        font-size: 14px;
    }
</style>
""", unsafe_allow_html=True)


# -------------------- TEXT EXTRACTION --------------------
def extract_text_from_pdf(uploaded_file):
    text = ""
    pdf_document = fitz.open(stream=uploaded_file.getvalue(), filetype="pdf")

    for page in pdf_document:
        text += page.get_text()

    return text


def extract_text_from_docx(uploaded_file):
    document = docx.Document(uploaded_file)
    text = ""

    for paragraph in document.paragraphs:
        text += paragraph.text + "\n"

    return text


# -------------------- BASIC DETAILS EXTRACTION --------------------
def extract_name(text):
    lines = text.split("\n")

    unwanted_words = [
        "resume", "curriculum", "vitae", "email", "phone",
        "mobile", "linkedin", "github", "address", "portfolio",
        "objective", "summary", "skills"
    ]

    for line in lines:
        line = line.strip()

        if not line:
            continue

        line_lower = line.lower()

        if any(word in line_lower for word in unwanted_words):
            continue

        if "@" in line:
            continue

        if re.search(r"\d", line):
            continue

        if len(line.split()) <= 4:
            return line

    return "Not found"


def extract_email(text):
    email_pattern = r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+"
    emails = re.findall(email_pattern, text)
    return emails[0] if emails else "Not found"


def extract_phone(text):
    simple_phone_pattern = r"[6-9]\d{9}"
    simple_phones = re.findall(simple_phone_pattern, text)

    return simple_phones[0] if simple_phones else "Not found"


def extract_links(text):
    url_pattern = r"https?://[^\s]+"
    urls = re.findall(url_pattern, text)

    linkedin = "Not found"
    github = "Not found"
    portfolio = "Not found"

    for url in urls:
        clean_url = url.strip().rstrip(".,)")
        lower_url = clean_url.lower()

        if "linkedin" in lower_url:
            linkedin = clean_url
        elif "github" in lower_url:
            github = clean_url
        elif portfolio == "Not found":
            portfolio = clean_url

    text_lower = text.lower()

    if linkedin == "Not found" and "linkedin" in text_lower:
        linkedin = "LinkedIn mentioned but full URL not detected"

    if github == "Not found" and "github" in text_lower:
        github = "GitHub mentioned but full URL not detected"

    return {
        "linkedin": linkedin,
        "github": github,
        "portfolio": portfolio
    }


# -------------------- SKILLS EXTRACTION --------------------
def get_skills_list():
    return [
        "python", "java", "c", "c++", "html", "css", "javascript",
        "typescript", "react", "node", "express", "django", "flask",
        "sql", "mysql", "postgresql", "mongodb", "firebase",
        "machine learning", "deep learning", "data science",
        "data analysis", "artificial intelligence", "nlp",
        "pandas", "numpy", "matplotlib", "seaborn",
        "tensorflow", "pytorch", "scikit-learn",
        "git", "github", "docker", "aws", "azure",
        "excel", "power bi", "tableau",
        "communication", "leadership", "teamwork",
        "problem solving", "critical thinking"
    ]


def create_skill_pattern(skill):
    escaped_skill = re.escape(skill)

    if skill in ["c", "c++"]:
        return r"(?<![a-zA-Z0-9+#])" + escaped_skill + r"(?![a-zA-Z0-9+#])"

    return r"\b" + escaped_skill + r"\b"


def extract_skills(text):
    skills_list = get_skills_list()
    text_lower = text.lower()

    found_skills = []

    for skill in skills_list:
        pattern = create_skill_pattern(skill)

        if re.search(pattern, text_lower):
            found_skills.append(skill.title())

    return sorted(list(set(found_skills)))


def extract_required_skills(job_description):
    skills_list = get_skills_list()
    jd_lower = job_description.lower()

    required_skills = []

    for skill in skills_list:
        pattern = create_skill_pattern(skill)

        if re.search(pattern, jd_lower):
            required_skills.append(skill.title())

    return sorted(list(set(required_skills)))


def find_present_skills(resume_skills, required_skills):
    resume_skills_lower = [skill.lower() for skill in resume_skills]
    present_skills = []

    for skill in required_skills:
        if skill.lower() in resume_skills_lower:
            present_skills.append(skill)

    return present_skills


def find_absent_skills(resume_skills, required_skills):
    resume_skills_lower = [skill.lower() for skill in resume_skills]
    absent_skills = []

    for skill in required_skills:
        if skill.lower() not in resume_skills_lower:
            absent_skills.append(skill)

    return absent_skills


# -------------------- EDUCATION AND EXPERIENCE --------------------
def extract_education(text):
    education_keywords = [
        "b.tech", "bachelor", "degree", "engineering",
        "computer science", "information technology",
        "intermediate", "diploma", "school", "university",
        "college", "cgpa", "gpa"
    ]

    text_lower = text.lower()
    found = []

    for keyword in education_keywords:
        if keyword in text_lower:
            found.append(keyword.title())

    return sorted(list(set(found)))


def extract_experience_keywords(text):
    experience_keywords = [
        "internship", "intern", "experience", "project",
        "developed", "created", "built", "designed",
        "implemented", "managed", "team", "worked",
        "deployed", "optimized", "analyzed", "trained",
        "automated", "integrated", "improved"
    ]

    text_lower = text.lower()
    found = []

    for keyword in experience_keywords:
        if keyword in text_lower:
            found.append(keyword.title())

    return sorted(list(set(found)))


# -------------------- ATS ANALYSIS --------------------
def get_action_verbs():
    return [
        "developed", "created", "built", "designed", "implemented",
        "deployed", "optimized", "automated", "analyzed", "trained",
        "managed", "integrated", "improved", "reduced", "increased"
    ]


def analyze_ats_readiness(text, email, phone, resume_skills, education, experience_keywords, links):
    text_lower = text.lower()

    has_projects = "project" in text_lower or "projects" in text_lower
    has_linkedin = links["linkedin"] != "Not found"
    has_github = links["github"] != "Not found"
    has_action_verbs = any(verb in text_lower for verb in get_action_verbs())

    quantified_pattern = r"\b\d+(\.\d+)?\s*(%|percent|projects|users|students|records|days|months|years|accuracy|marks|hours)\b"
    has_numbers = bool(re.search(quantified_pattern, text_lower))

    ats_checks = [
        {
            "title": "Email address found",
            "status": email != "Not found",
            "good": "Recruiter can contact the candidate through email.",
            "bad": "Add a professional email address at the top of the resume."
        },
        {
            "title": "Phone number found",
            "status": phone != "Not found",
            "good": "Phone number is available for recruiter communication.",
            "bad": "Add a valid phone number near the candidate name."
        },
        {
            "title": "Skills section detected",
            "status": len(resume_skills) >= 3,
            "good": "Resume contains enough detectable technical skills.",
            "bad": "Add a clear Skills section with tools, languages, and technologies."
        },
        {
            "title": "Education details detected",
            "status": len(education) > 0,
            "good": "Education-related keywords are present.",
            "bad": "Add degree, college, branch, CGPA, or graduation year."
        },
        {
            "title": "Project or experience proof detected",
            "status": has_projects or len(experience_keywords) >= 3,
            "good": "Resume has project or experience-related content.",
            "bad": "Add at least 2 projects with technologies used and outcomes."
        },
        {
            "title": "Action verbs detected",
            "status": has_action_verbs,
            "good": "Resume uses action-oriented words.",
            "bad": "Use words like developed, implemented, deployed, optimized, and automated."
        },
        {
            "title": "Measurable achievements detected",
            "status": has_numbers,
            "good": "Resume contains numbers or measurable impact.",
            "bad": "Add measurable results like accuracy, percentage improvement, users, or project count."
        },
        {
            "title": "GitHub or LinkedIn detected",
            "status": has_github or has_linkedin,
            "good": "Resume contains an online professional profile.",
            "bad": "Add GitHub or LinkedIn to improve recruiter trust."
        }
    ]

    return ats_checks


def calculate_ats_score(ats_checks):
    if not ats_checks:
        return 0

    passed = 0

    for check in ats_checks:
        if check["status"]:
            passed += 1

    score = (passed / len(ats_checks)) * 100
    return round(score, 2)


# -------------------- SCORE CALCULATION --------------------
def calculate_resume_score(present_skills, required_skills):
    if not required_skills:
        return 0

    score = (len(present_skills) / len(required_skills)) * 100
    return round(score, 2)


def get_score_label(score):
    if score >= 80:
        return "Strong Fit"
    elif score >= 60:
        return "Good Fit"
    elif score >= 40:
        return "Average Fit"
    else:
        return "Needs Improvement"


# -------------------- RECRUITER + INTERVIEW FUNCTIONS --------------------
def generate_recruiter_summary(name, resume_score, ats_score, present_skills, absent_skills):
    candidate_name = name if name != "Not found" else "The candidate"

    if resume_score >= 80 and ats_score >= 70:
        summary = (
            f"{candidate_name} appears to be a strong candidate for this role. "
            f"The resume matches several important job skills and has good ATS readiness."
        )
    elif resume_score >= 50:
        summary = (
            f"{candidate_name} shows partial alignment with the job description. "
            f"The candidate has relevant skills but should improve missing areas before applying."
        )
    else:
        summary = (
            f"{candidate_name} needs resume improvements before applying for this role. "
            f"The resume should include more job-specific skills, stronger project proof, and measurable achievements."
        )

    if present_skills:
        summary += " Key matching skills include " + ", ".join(present_skills[:5]) + "."

    if absent_skills:
        summary += " Important missing skills include " + ", ".join(absent_skills[:5]) + "."

    return summary


def generate_resume_red_flags(email, phone, resume_skills, education, experience_keywords, ats_checks):
    red_flags = []

    if email == "Not found":
        red_flags.append("Email address is missing. Recruiters may not be able to contact the candidate easily.")

    if phone == "Not found":
        red_flags.append("Phone number is missing. Add it near the candidate name.")

    if len(resume_skills) < 3:
        red_flags.append("Very few skills are detected. Add a clear Skills section.")

    if not education:
        red_flags.append("Education details are not clearly detected.")

    if len(experience_keywords) < 2:
        red_flags.append("Project or experience proof is weak. Add more project details.")

    for check in ats_checks:
        if not check["status"] and check["bad"] not in red_flags:
            red_flags.append(check["bad"])

    if not red_flags:
        red_flags.append("No major red flags detected. Resume structure looks good.")

    return red_flags[:8]


def generate_strengths(resume_skills, present_skills, education, experience_keywords, ats_score):
    strengths = []

    if present_skills:
        strengths.append(
            "Your resume already matches important job skills like "
            + ", ".join(present_skills[:5])
            + "."
        )

    if len(resume_skills) >= 6:
        strengths.append(
            "Your resume shows a broad technical skill set, which is useful for technical screening rounds."
        )

    if education:
        strengths.append(
            "Your education section contains relevant academic keywords, which helps recruiters understand your background quickly."
        )

    if experience_keywords:
        strengths.append(
            "Your resume includes project or experience-related words like "
            + ", ".join(experience_keywords[:5])
            + ", which can help during interview discussion."
        )

    if ats_score >= 70:
        strengths.append(
            "Your resume has good ATS readiness because it includes important recruiter-friendly sections."
        )

    if not strengths:
        strengths.append(
            "Your resume has basic information, but it needs stronger skills, projects, and measurable achievements."
        )

    return strengths


def generate_improvement_tips(absent_skills, score, ats_checks):
    tips = []

    if absent_skills:
        tips.append(
            "Add missing job-related skills if you genuinely know them: "
            + ", ".join(absent_skills[:6])
            + "."
        )

        tips.append(
            "For every missing important skill, add at least one project line showing where you used or learned that skill."
        )

    if score < 60:
        tips.append(
            "Your match score is low, so customize the resume for this job description before applying."
        )

    for check in ats_checks:
        if not check["status"]:
            tips.append(check["bad"])

    tips.append(
        "Add measurable achievements, for example: 'Improved accuracy by 15%' or 'Reduced manual work by 30%'."
    )

    tips.append(
        "Use strong action verbs like developed, implemented, optimized, deployed, analyzed, and automated."
    )

    return list(dict.fromkeys(tips))


def generate_technical_questions(present_skills, absent_skills, resume_skills):
    questions = []

    skills_for_questions = present_skills[:5]

    if not skills_for_questions:
        skills_for_questions = resume_skills[:5]

    for skill in skills_for_questions:
        questions.append(f"Explain one project where you used {skill}.")
        questions.append(f"What challenges did you face while working with {skill}?")

    for skill in absent_skills[:3]:
        questions.append(f"This job requires {skill}. What is your current understanding of it?")
        questions.append(f"How would you learn and apply {skill} in a real project?")

    if not questions:
        questions = [
            "Tell me about one project from your resume.",
            "What was your role in that project?",
            "What problem did your project solve?",
            "What technologies did you use and why?"
        ]

    return questions[:10]


def generate_hr_questions():
    return [
        "Tell me about yourself.",
        "Why should we hire you?",
        "What are your strengths and weaknesses?",
        "Tell me about a difficult situation you handled.",
        "Where do you see yourself in the next 3 years?",
        "Why are you interested in this role?"
    ]


def generate_self_intro(name, resume_skills, present_skills, absent_skills):
    candidate_name = name if name != "Not found" else "I"

    top_skills = present_skills[:4] if present_skills else resume_skills[:4]

    if top_skills:
        skills_text = ", ".join(top_skills)
    else:
        skills_text = "software development and problem solving"

    intro = (
        f"Hello, my name is {candidate_name}. "
        f"I am interested in this role because it matches my skills in {skills_text}. "
        f"I have worked on projects where I applied technical knowledge, problem solving, and continuous learning. "
        f"I am especially focused on improving my practical project experience and contributing to real-world solutions. "
    )

    if absent_skills:
        intro += (
            f"I also noticed that this role values skills like {', '.join(absent_skills[:3])}, "
            f"and I am actively improving in those areas."
        )

    return intro


def generate_interview_talking_points(resume_score, ats_score, present_skills, absent_skills):
    points = []

    points.append(
        "I built this project using Streamlit so the frontend and backend can run together in a single Python app."
    )

    points.append(
        "I used text extraction from PDF and DOCX resumes, then applied regex-based parsing to extract emails, phone numbers, skills, and profile details."
    )

    points.append(
        "I designed a job matching algorithm that compares required job description skills with resume skills."
    )

    points.append(
        f"The app calculates a resume match score and ATS readiness score. In this test, the resume score is {resume_score}% and ATS score is {ats_score}%."
    )

    if present_skills:
        points.append(
            "The app separates matching skills and missing skills clearly, which helps candidates customize their resume."
        )

    if absent_skills:
        points.append(
            "The app also gives improvement suggestions based on missing skills and ATS red flags."
        )

    points.append(
        "A unique feature is Interview Coach Mode, which generates technical questions, HR questions, and a self-introduction based on the resume."
    )

    points.append(
        "I also added a deploy-safe chatbot that answers resume-related questions without using paid APIs or Ollama."
    )

    return points


# -------------------- CHATBOT FUNCTION --------------------
def answer_user_question(
    question,
    name,
    email,
    phone,
    links,
    resume_skills,
    required_skills,
    present_skills,
    absent_skills,
    resume_score,
    ats_score,
    recruiter_summary,
    red_flags,
    strengths,
    tips,
    technical_questions,
    hr_questions,
    self_intro,
    talking_points
):
    q = question.lower()

    if "name" in q:
        return f"The candidate name detected from the resume is: {name}."

    if "email" in q or "contact" in q:
        return f"Email: {email}\n\nPhone: {phone}"

    if "phone" in q or "mobile" in q:
        return f"The phone number detected is: {phone}."

    if "linkedin" in q:
        return f"LinkedIn: {links['linkedin']}"

    if "github" in q:
        return f"GitHub: {links['github']}"

    if "portfolio" in q:
        return f"Portfolio: {links['portfolio']}"

    if "all skills" in q or "resume skills" in q or "skills found" in q:
        if resume_skills:
            return "Skills found in the resume:\n\n" + ", ".join(resume_skills)
        return "No skills were detected from the current skill database."

    if "required skills" in q or "job skills" in q:
        if required_skills:
            return "Required skills detected from the job description:\n\n" + ", ".join(required_skills)
        return "No required skills were detected. Paste a job description to analyze required skills."

    if "present skills" in q or "matching skills" in q or "matched skills" in q:
        if present_skills:
            return "These required skills are present in the resume:\n\n" + ", ".join(present_skills)
        return "No required skills are currently matching with the resume."

    if "missing skills" in q or "absent skills" in q or "not present" in q:
        if absent_skills:
            return "These skills are missing from the resume:\n\n" + ", ".join(absent_skills)
        return "No missing skills found. The resume covers the detected job skills well."

    if "resume score" in q or "match score" in q or "job match" in q:
        return f"The resume match score is {resume_score}%. This score is based on how many required job skills are found in the resume."

    if "ats" in q:
        return f"The ATS readiness score is {ats_score}%. This checks contact details, skills, education, projects, action verbs, measurable achievements, and professional links."

    if "summary" in q or "recruiter" in q:
        return recruiter_summary

    if "red flag" in q or "weakness" in q:
        return "Resume red flags:\n\n" + "\n".join([f"- {flag}" for flag in red_flags])

    if "strength" in q or "strong points" in q:
        return "Candidate strengths:\n\n" + "\n".join([f"- {item}" for item in strengths])

    if "improve" in q or "suggestion" in q or "tips" in q or "better" in q:
        return "Resume improvement suggestions:\n\n" + "\n".join([f"- {item}" for item in tips])

    if "technical question" in q or "technical interview" in q:
        return "Possible technical interview questions:\n\n" + "\n".join(
            [f"{index + 1}. {question}" for index, question in enumerate(technical_questions)]
        )

    if "hr question" in q or "hr interview" in q:
        return "Possible HR interview questions:\n\n" + "\n".join(
            [f"{index + 1}. {question}" for index, question in enumerate(hr_questions)]
        )

    if "introduce" in q or "introduction" in q or "tell me about yourself" in q:
        return self_intro

    if "explain project" in q or "project explanation" in q or "interview explanation" in q:
        return "You can explain this project like this:\n\n" + "\n".join(
            [f"- {point}" for point in talking_points]
        )

    if "hire" in q or "shortlist" in q:
        if resume_score >= 70 and ats_score >= 70:
            return "The candidate has a good chance of being shortlisted because the resume has good job skill alignment and ATS readiness."
        elif resume_score >= 40:
            return "The candidate has a moderate chance. The resume should be customized by adding missing skills and stronger project proof."
        else:
            return "The candidate needs improvement before applying. The resume should include more job-specific skills, projects, measurable achievements, and ATS-friendly details."

    return (
        "I can answer questions about the uploaded resume, job match score, ATS score, present skills, missing skills, "
        "resume improvements, interview questions, self-introduction, and project explanation.\n\n"
        "Try asking:\n"
        "- What are the missing skills?\n"
        "- What is the ATS score?\n"
        "- How can I improve this resume?\n"
        "- Give me technical interview questions.\n"
        "- How should I explain this project in interview?"
    )


# -------------------- REPORT FUNCTION --------------------
def build_download_report(
    name,
    email,
    phone,
    links,
    recruiter_summary,
    red_flags,
    resume_skills,
    required_skills,
    present_skills,
    absent_skills,
    resume_score,
    ats_score,
    ats_checks,
    strengths,
    tips,
    technical_questions,
    hr_questions,
    self_intro,
    talking_points
):
    ats_result_text = ""

    for check in ats_checks:
        status = "PASS" if check["status"] else "IMPROVE"
        ats_result_text += f"- {check['title']}: {status}\n"

    report = f"""
AI RESUME PARSER - ATS + INTERVIEW REPORT

Candidate Details
-----------------
Name: {name}
Email: {email}
Phone: {phone}
LinkedIn: {links["linkedin"]}
GitHub: {links["github"]}
Portfolio: {links["portfolio"]}

Recruiter Summary
-----------------
{recruiter_summary}

Resume Match Score
------------------
Score: {resume_score}%
Fit Level: {get_score_label(resume_score)}

ATS Readiness Score
-------------------
ATS Score: {ats_score}%

ATS Checklist
-------------
{ats_result_text}

Skills Found in Resume
----------------------
{", ".join(resume_skills) if resume_skills else "No skills found"}

Required Skills From Job Description
------------------------------------
{", ".join(required_skills) if required_skills else "No required skills detected"}

Present Skills
--------------
{", ".join(present_skills) if present_skills else "No present required skills found"}

Absent Skills
-------------
{", ".join(absent_skills) if absent_skills else "No absent skills found"}

Resume Red Flags
----------------
""" + "\n".join([f"- {item}" for item in red_flags]) + """

Candidate Strengths
-------------------
""" + "\n".join([f"- {item}" for item in strengths]) + """

Improvement Suggestions
-----------------------
""" + "\n".join([f"- {item}" for item in tips]) + """

30-Second Self Introduction
---------------------------
""" + self_intro + """

Technical Interview Questions
-----------------------------
""" + "\n".join([f"{index + 1}. {question}" for index, question in enumerate(technical_questions)]) + """

HR Interview Questions
----------------------
""" + "\n".join([f"{index + 1}. {question}" for index, question in enumerate(hr_questions)]) + """

Project Explanation Points For Interview
----------------------------------------
""" + "\n".join([f"- {item}" for item in talking_points])

    return report


# -------------------- UI HELPERS --------------------
def render_badges(skills, badge_class, icon):
    html_text = ""

    for skill in skills:
        safe_skill = html.escape(skill)
        html_text += f'<span class="{badge_class}">{icon} {safe_skill}</span>'

    st.markdown(html_text, unsafe_allow_html=True)


def render_ats_checks(ats_checks):
    for check in ats_checks:
        safe_title = html.escape(check["title"])
        safe_good = html.escape(check["good"])
        safe_bad = html.escape(check["bad"])

        if check["status"]:
            st.markdown(
                f'<div class="ats-pass">✅ {safe_title}<br><small>{safe_good}</small></div>',
                unsafe_allow_html=True
            )
        else:
            st.markdown(
                f'<div class="ats-fail">⚠️ {safe_title}<br><small>{safe_bad}</small></div>',
                unsafe_allow_html=True
            )


def landing_page():
    st.markdown("""
    <div class="section-card">
        <h2>What makes this project unique?</h2>
        <p>
        This app is built like a mini recruiter dashboard. It does not stop at extracting resume text.
        It checks job match, ATS readiness, missing skills, resume red flags, interview preparation,
        and also includes a resume chatbot.
        </p>
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3 = st.columns(3)

    with c1:
        st.markdown("""
        <div class="landing-card">
            <h3>📄 Resume Parser</h3>
            <p>Extracts text from PDF and DOCX resumes, then identifies candidate details, skills, education, and project keywords.</p>
        </div>
        """, unsafe_allow_html=True)

    with c2:
        st.markdown("""
        <div class="landing-card">
            <h3>🎯 Job Match Engine</h3>
            <p>Compares resume skills with job description requirements and separates present skills from absent skills.</p>
        </div>
        """, unsafe_allow_html=True)

    with c3:
        st.markdown("""
        <div class="landing-card">
            <h3>💬 Resume Chatbot</h3>
            <p>Answers questions about the resume, ATS score, missing skills, strengths, and interview preparation.</p>
        </div>
        """, unsafe_allow_html=True)

    c4, c5, c6 = st.columns(3)

    with c4:
        st.markdown("""
        <div class="landing-card">
            <h3>✅ ATS Readiness</h3>
            <p>Checks whether the resume has contact details, skills, projects, action verbs, measurable impact, and professional links.</p>
        </div>
        """, unsafe_allow_html=True)

    with c5:
        st.markdown("""
        <div class="landing-card">
            <h3>🚩 Resume Red Flags</h3>
            <p>Finds weak areas that may reduce shortlisting chances and gives clear suggestions to fix them.</p>
        </div>
        """, unsafe_allow_html=True)

    with c6:
        st.markdown("""
        <div class="landing-card">
            <h3>⬇️ Download Report</h3>
            <p>Creates a complete ATS and interview preparation report that candidates can save and use later.</p>
        </div>
        """, unsafe_allow_html=True)


# -------------------- MAIN UI --------------------
# -------------------- MAIN UI --------------------
if "analysis_data" not in st.session_state:
    st.session_state.analysis_data = None


def show_upload_required_message():
    st.info("Please go to the 'Upload & Analyze' tab and upload a resume first.")


st.markdown("""
<div class="hero-box">
    <h1>AI Resume Parser + ATS Interview Coach</h1>
    <p>Parse resumes, compare job descriptions, check ATS readiness, chat with resume data, and prepare for interviews.</p>
</div>
""", unsafe_allow_html=True)


home_tab, upload_tab, profile_tab, match_tab, ats_tab, coach_tab, chatbot_tab, explain_tab = st.tabs(
    [
        "Home",
        "Upload & Analyze",
        "Candidate Profile",
        "Job Match",
        "ATS Check",
        "Interview Coach",
        "Resume Chatbot",
        "Project Explanation"
    ]
)


# -------------------- HOME TAB --------------------
with home_tab:
    landing_page()

    st.markdown("""
    <div class="section-card">
        <h3>How to use this app</h3>
        <p>
        Step 1: Open the Upload & Analyze tab.<br>
        Step 2: Upload a PDF or DOCX resume.<br>
        Step 3: Paste a job description or use the sample one.<br>
        Step 4: Check profile, job match, ATS score, interview coach, and chatbot tabs.
        </p>
    </div>
    """, unsafe_allow_html=True)


# -------------------- UPLOAD TAB --------------------
with upload_tab:
    st.subheader("Upload Resume and Job Description")

    left_col, right_col = st.columns([1, 1])

    with left_col:
        uploaded_file = st.file_uploader(
            "Upload Resume",
            type=["pdf", "docx"]
        )

    with right_col:
        sample_jd = """
We are looking for a Python developer with knowledge of Django, SQL, Machine Learning, GitHub, HTML, CSS, communication skills, and problem solving. The candidate should have experience building web applications, working with databases, and deploying projects.
"""

        if st.button("Use Sample Job Description"):
            st.session_state.job_description = sample_jd.strip()

        job_description = st.text_area(
            "Paste Job Description",
            height=160,
            placeholder="Paste the job description here...",
            key="job_description"
        )

    if uploaded_file is None:
        st.info("Upload a resume to start the analysis.")
    else:
        file_type = uploaded_file.name.split(".")[-1].lower()

        try:
            if file_type == "pdf":
                resume_text = extract_text_from_pdf(uploaded_file)
            elif file_type == "docx":
                resume_text = extract_text_from_docx(uploaded_file)
            else:
                st.error("Unsupported file format.")
                resume_text = ""

            if resume_text:
                name = extract_name(resume_text)
                email = extract_email(resume_text)
                phone = extract_phone(resume_text)
                links = extract_links(resume_text)
                resume_skills = extract_skills(resume_text)
                education = extract_education(resume_text)
                experience_keywords = extract_experience_keywords(resume_text)

                ats_checks = analyze_ats_readiness(
                    resume_text,
                    email,
                    phone,
                    resume_skills,
                    education,
                    experience_keywords,
                    links
                )

                ats_score = calculate_ats_score(ats_checks)

                required_skills = []
                present_skills = []
                absent_skills = []
                resume_score = 0

                if job_description:
                    required_skills = extract_required_skills(job_description)
                    present_skills = find_present_skills(resume_skills, required_skills)
                    absent_skills = find_absent_skills(resume_skills, required_skills)
                    resume_score = calculate_resume_score(present_skills, required_skills)

                recruiter_summary = generate_recruiter_summary(
                    name,
                    resume_score,
                    ats_score,
                    present_skills,
                    absent_skills
                )

                red_flags = generate_resume_red_flags(
                    email,
                    phone,
                    resume_skills,
                    education,
                    experience_keywords,
                    ats_checks
                )

                strengths = generate_strengths(
                    resume_skills,
                    present_skills,
                    education,
                    experience_keywords,
                    ats_score
                )

                tips = generate_improvement_tips(
                    absent_skills,
                    resume_score,
                    ats_checks
                )

                technical_questions = generate_technical_questions(
                    present_skills,
                    absent_skills,
                    resume_skills
                )

                hr_questions = generate_hr_questions()

                self_intro = generate_self_intro(
                    name,
                    resume_skills,
                    present_skills,
                    absent_skills
                )

                talking_points = generate_interview_talking_points(
                    resume_score,
                    ats_score,
                    present_skills,
                    absent_skills
                )

                st.session_state.analysis_data = {
                    "resume_text": resume_text,
                    "name": name,
                    "email": email,
                    "phone": phone,
                    "links": links,
                    "resume_skills": resume_skills,
                    "education": education,
                    "experience_keywords": experience_keywords,
                    "ats_checks": ats_checks,
                    "ats_score": ats_score,
                    "required_skills": required_skills,
                    "present_skills": present_skills,
                    "absent_skills": absent_skills,
                    "resume_score": resume_score,
                    "recruiter_summary": recruiter_summary,
                    "red_flags": red_flags,
                    "strengths": strengths,
                    "tips": tips,
                    "technical_questions": technical_questions,
                    "hr_questions": hr_questions,
                    "self_intro": self_intro,
                    "talking_points": talking_points
                }

                st.success("Resume uploaded and analyzed successfully!")

                d = st.session_state.analysis_data

                metric1, metric2, metric3, metric4 = st.columns(4)

                with metric1:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h3>Resume Score</h3>
                        <p>{d["resume_score"]}%</p>
                    </div>
                    """, unsafe_allow_html=True)

                with metric2:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h3>ATS Score</h3>
                        <p>{d["ats_score"]}%</p>
                    </div>
                    """, unsafe_allow_html=True)

                with metric3:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h3>Skills Found</h3>
                        <p>{len(d["resume_skills"])}</p>
                    </div>
                    """, unsafe_allow_html=True)

                with metric4:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h3>Missing Skills</h3>
                        <p>{len(d["absent_skills"])}</p>
                    </div>
                    """, unsafe_allow_html=True)

                if st.button("Clear Analysis"):
                    st.session_state.analysis_data = None
                    st.session_state.chat_messages = [
                        {
                            "role": "assistant",
                            "content": "Hi! I am your Resume Assistant. Upload a resume and ask me anything about the analysis."
                        }
                    ]
                    st.rerun()

        except Exception as error:
            st.error(f"Something went wrong while reading the resume: {error}")


data = st.session_state.analysis_data


# -------------------- CANDIDATE PROFILE TAB --------------------
with profile_tab:
    if data is None:
        show_upload_required_message()
    else:
        st.subheader("Candidate Overview")

        col1, col2, col3 = st.columns(3)

        with col1:
            st.markdown(f"""
            <div class="info-card">
                <h4>Name</h4>
                <p>{html.escape(data["name"])}</p>
            </div>
            """, unsafe_allow_html=True)

        with col2:
            st.markdown(f"""
            <div class="info-card">
                <h4>Email</h4>
                <p>{html.escape(data["email"])}</p>
            </div>
            """, unsafe_allow_html=True)

        with col3:
            st.markdown(f"""
            <div class="info-card">
                <h4>Phone</h4>
                <p>{html.escape(data["phone"])}</p>
            </div>
            """, unsafe_allow_html=True)

        st.subheader("Professional Links")

        link_col1, link_col2, link_col3 = st.columns(3)

        with link_col1:
            st.write("**LinkedIn:**", data["links"]["linkedin"])

        with link_col2:
            st.write("**GitHub:**", data["links"]["github"])

        with link_col3:
            st.write("**Portfolio:**", data["links"]["portfolio"])

        st.subheader("Skills Found in Resume")

        if data["resume_skills"]:
            render_badges(data["resume_skills"], "resume-skill-badge", "🔹")
        else:
            st.warning("No skills found from the current skill database.")

        col4, col5 = st.columns(2)

        with col4:
            st.subheader("Education Keywords")

            if data["education"]:
                for item in data["education"]:
                    st.write(f"✅ {item}")
            else:
                st.warning("No education keywords found.")

        with col5:
            st.subheader("Experience / Project Keywords")

            if data["experience_keywords"]:
                for item in data["experience_keywords"]:
                    st.write(f"✅ {item}")
            else:
                st.warning("No experience keywords found.")


# -------------------- JOB MATCH TAB --------------------
with match_tab:
    if data is None:
        show_upload_required_message()
    else:
        if data["required_skills"]:
            st.markdown("""
            <div class="score-card">
                <h3>Resume Match Score</h3>
                <p>This score is based on how many required job skills are found in the resume.</p>
            </div>
            """, unsafe_allow_html=True)

            st.progress(data["resume_score"] / 100)
            st.write(f"### Score: {data['resume_score']}% — {get_score_label(data['resume_score'])}")

            if data["resume_score"] >= 80:
                st.success("Strong fit. This resume matches the job description well.")
            elif data["resume_score"] >= 60:
                st.info("Good fit. Improve a few missing skills to make it stronger.")
            elif data["resume_score"] >= 40:
                st.warning("Average fit. Customize your resume before applying.")
            else:
                st.error("Needs improvement. Add more relevant skills and project proof.")

            st.subheader("Recruiter Summary")
            st.markdown(
                f'<div class="pitch-box">{html.escape(data["recruiter_summary"])}</div>',
                unsafe_allow_html=True
            )

            present_col, absent_col = st.columns(2)

            with present_col:
                st.markdown("""
                <div class="section-card">
                    <h3>✅ Present Skills</h3>
                    <p>These required skills are already found in the resume.</p>
                </div>
                """, unsafe_allow_html=True)

                if data["present_skills"]:
                    render_badges(data["present_skills"], "present-badge", "✅")
                else:
                    st.warning("No required skills are present in the resume.")

            with absent_col:
                st.markdown("""
                <div class="section-card">
                    <h3>❌ Absent Skills</h3>
                    <p>These required skills are missing from the resume.</p>
                </div>
                """, unsafe_allow_html=True)

                if data["absent_skills"]:
                    render_badges(data["absent_skills"], "absent-badge", "❌")
                else:
                    st.success("No missing skills found. Great job!")
        else:
            st.info("Paste a job description in the Upload & Analyze tab to unlock job match analysis.")


# -------------------- ATS TAB --------------------
with ats_tab:
    if data is None:
        show_upload_required_message()
    else:
        st.subheader("ATS Recruiter Check")

        st.markdown("""
        <div class="section-card">
            <h3>What this checks</h3>
            <p>This section checks whether the resume has recruiter-friendly and ATS-friendly elements like contact details, skills, projects, action verbs, measurable achievements, and professional links.</p>
        </div>
        """, unsafe_allow_html=True)

        st.progress(data["ats_score"] / 100)
        st.write(f"### ATS Readiness Score: {data['ats_score']}%")

        if data["ats_score"] >= 80:
            st.success("Excellent ATS readiness.")
        elif data["ats_score"] >= 60:
            st.info("Good ATS readiness, but some improvements are possible.")
        else:
            st.warning("Resume needs improvement for ATS and recruiter screening.")

        render_ats_checks(data["ats_checks"])

        st.subheader("Resume Red Flags")

        for flag in data["red_flags"]:
            st.markdown(
                f'<div class="red-flag-box">🚩 {html.escape(flag)}</div>',
                unsafe_allow_html=True
            )


# -------------------- INTERVIEW COACH TAB --------------------
with coach_tab:
    if data is None:
        show_upload_required_message()
    else:
        st.markdown("""
        <div class="section-card">
            <h2>🎯 Interview Coach Mode</h2>
            <p>This section helps the candidate prepare for interviews based on resume content and job requirements.</p>
        </div>
        """, unsafe_allow_html=True)

        coach_tab1, coach_tab2, coach_tab3, coach_tab4 = st.tabs(
            [
                "Strengths",
                "Improve Resume",
                "Interview Questions",
                "Self Introduction"
            ]
        )

        with coach_tab1:
            st.subheader("Candidate Strengths")

            for strength in data["strengths"]:
                st.markdown(
                    f'<div class="tip-box">✅ {html.escape(strength)}</div>',
                    unsafe_allow_html=True
                )

        with coach_tab2:
            st.subheader("Resume Improvement Suggestions")

            for tip in data["tips"]:
                st.markdown(
                    f'<div class="tip-box">💡 {html.escape(tip)}</div>',
                    unsafe_allow_html=True
                )

        with coach_tab3:
            st.subheader("Technical Interview Questions")

            for index, question in enumerate(data["technical_questions"], start=1):
                st.markdown(
                    f'<div class="question-box"><b>Q{index}.</b> {html.escape(question)}</div>',
                    unsafe_allow_html=True
                )

            st.subheader("HR Interview Questions")

            for index, question in enumerate(data["hr_questions"], start=1):
                st.markdown(
                    f'<div class="question-box"><b>Q{index}.</b> {html.escape(question)}</div>',
                    unsafe_allow_html=True
                )

        with coach_tab4:
            st.subheader("30-Second Self Introduction")

            st.markdown(
                f'<div class="pitch-box">{html.escape(data["self_intro"])}</div>',
                unsafe_allow_html=True
            )

            st.info("You can practice this answer before interviews and modify it based on the company.")


# -------------------- CHATBOT TAB --------------------
with chatbot_tab:
    st.subheader("💬 Resume Assistant Chatbot")

    st.markdown("""
    <div class="chatbot-help-box">
        <h3>Ask questions about this resume</h3>
        <p>
            This chatbot answers from the uploaded resume, job description, ATS analysis,
            missing skills, interview questions, and project explanation.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if data is None:
        st.warning("Upload a resume first in the Upload & Analyze tab. Then the chatbot can answer resume-based questions.")
    else:
        st.write("Example questions:")
        st.write("• What are the missing skills?")
        st.write("• What is the ATS score?")
        st.write("• How can I improve this resume?")
        st.write("• Give me technical interview questions.")
        st.write("• How should I explain this project in interview?")

        for message in st.session_state.chat_messages:
            with st.chat_message(message["role"]):
                st.write(message["content"])

        user_question = st.chat_input("Ask something about the resume...")

        if user_question:
            st.session_state.chat_messages.append(
                {
                    "role": "user",
                    "content": user_question
                }
            )

            bot_answer = answer_user_question(
                user_question,
                data["name"],
                data["email"],
                data["phone"],
                data["links"],
                data["resume_skills"],
                data["required_skills"],
                data["present_skills"],
                data["absent_skills"],
                data["resume_score"],
                data["ats_score"],
                data["recruiter_summary"],
                data["red_flags"],
                data["strengths"],
                data["tips"],
                data["technical_questions"],
                data["hr_questions"],
                data["self_intro"],
                data["talking_points"]
            )

            st.session_state.chat_messages.append(
                {
                    "role": "assistant",
                    "content": bot_answer
                }
            )

            st.rerun()


# -------------------- PROJECT EXPLANATION TAB --------------------
with explain_tab:
    if data is None:
        show_upload_required_message()
    else:
        st.subheader("How to Explain This Project in Interview")

        for point in data["talking_points"]:
            st.markdown(
                f'<div class="tip-box">🎤 {html.escape(point)}</div>',
                unsafe_allow_html=True
            )

        st.subheader("Best Interview Answer")

        st.markdown("""
        <div class="pitch-box">
        I built an AI Resume Parser and ATS Interview Coach using Python and Streamlit. 
        The app extracts resume text from PDF and DOCX files, identifies candidate information,
        detects skills, compares them with a job description, calculates a resume match score,
        checks ATS readiness, generates interview preparation guidance, and includes a chatbot
        that answers questions about the resume analysis. I designed it as a recruiter-style dashboard
        so candidates can understand their resume strengths, missing skills, red flags, and possible
        interview questions before applying.
        </div>
        """, unsafe_allow_html=True)


# -------------------- DOWNLOAD REPORT --------------------
if data is not None:
    report_text = build_download_report(
        data["name"],
        data["email"],
        data["phone"],
        data["links"],
        data["recruiter_summary"],
        data["red_flags"],
        data["resume_skills"],
        data["required_skills"],
        data["present_skills"],
        data["absent_skills"],
        data["resume_score"],
        data["ats_score"],
        data["ats_checks"],
        data["strengths"],
        data["tips"],
        data["technical_questions"],
        data["hr_questions"],
        data["self_intro"],
        data["talking_points"]
    )

    st.download_button(
        label="⬇️ Download ATS + Interview Report",
        data=report_text,
        file_name="ats_interview_report.txt",
        mime="text/plain"
    )

    with st.expander("View Extracted Resume Text"):
        st.text_area("Extracted Text", data["resume_text"], height=300)

st.markdown("""
<div class="footer-box">
    Built with Python + Streamlit | AI Resume Parser + ATS Interview Coach + Resume Chatbot
</div>
""", unsafe_allow_html=True)