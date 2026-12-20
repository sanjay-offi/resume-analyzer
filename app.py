import re
import pdfplumber
import docx
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

SKILLS = [
    "python", "java", "sql", "machine learning", "deep learning", "flask",
    "django", "html", "css", "javascript", "react", "git", "excel",
    "communication", "data analysis", "pandas", "numpy", "c++",
    "mysql", "mongodb", "php", "node", "power bi", "tableau",
]

def read_resume(file):
    name = file.name.lower()
    if name.endswith(".pdf"):
        text = ""
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages:
                text += (page.extract_text() or "") + "\n"
        return text
    if name.endswith(".docx"):
        d = docx.Document(file)
        return "\n".join(p.text for p in d.paragraphs)
    return ""

def get_email(text):
    m = re.search(r"[\w\.-]+@[\w\.-]+\.\w+", text)
    return m.group(0) if m else "Not found"

def get_phone(text):
    m = re.search(r"(\+?\d[\d\s-]{8,13}\d)", text)
    return m.group(0) if m else "Not found"

def get_skills(text):
    text = text.lower()
    return [s for s in SKILLS if s in text]

def match_score(resume, jd):
    vec = TfidfVectorizer(stop_words="english").fit_transform([resume, jd])
    return round(cosine_similarity(vec[0], vec[1])[0][0] * 100, 1)

st.markdown("""
<style>
.title {
    background: linear-gradient(90deg, #7C3AED, #EC4899);
    padding: 20px;
    border-radius: 12px;
    color: white;
    text-align: center;
    font-size: 32px;
    font-weight: bold;
    margin-bottom: 20px;
}
</style>
<div class="title">🚀 AI Resume Analyzer</div>
""", unsafe_allow_html=True)

file = st.file_uploader("Resume upload pannu", type=["pdf", "docx"])
jd = st.text_area("Job Description paste pannu")

if file and st.button("Analyze"):
    text = read_resume(file)

    st.subheader("Basic Info")
    st.write("Email:", get_email(text))
    st.write("Phone:", get_phone(text))

    found = get_skills(text)
    st.subheader("Skills found")
    st.write(", ".join(found) if found else "None")

    if jd:
        score = match_score(text, jd)
        st.subheader(f"Match Score: {score}%")
        st.progress(min(int(score), 100))
        missing = [s for s in get_skills(jd) if s not in found]
        st.subheader("Missing skills")
        st.write(", ".join(missing) if missing else "Nothing missing 🎉")