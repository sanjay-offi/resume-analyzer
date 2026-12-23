import re
from collections import Counter
from html import escape

import docx
import pdfplumber
import streamlit as st
from sklearn.feature_extraction.text import ENGLISH_STOP_WORDS

st.set_page_config(page_title="Resume Analyzer", page_icon="📄", layout="centered")

SKILLS = """python,java,sql,javascript,html,css,react,git,c++,machine learning,data analysis,
excel,power bi,tableau,autocad,solidworks,revit,staad pro,matlab,plc,scada,vlsi,embedded c,iot,
tally,gst,accounting,auditing,taxation,payroll,digital marketing,seo,social media,content writing,
sales,customer service,recruitment,graphic design,photoshop,figma,video editing,canva,
patient care,nursing,pharmacy,teaching,lesson planning,classroom management,
cooking,food safety,housekeeping,driving,inventory,logistics,supply chain,
project management,communication,teamwork,leadership,problem solving,time management,ms office""".replace("\n", "").split(",")

FILLER = set("""job role work working candidate candidates required requirements requirement skills skill
experience experienced years year ability able knowledge good strong excellent looking team company
responsibilities responsibility preferred include including must should will join hiring apply
position salary location description plus etc using use new need needs ideal degree""".split())

st.markdown("""<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@400;600;800&display=swap');
@keyframes flow {0%{background-position:0% 50%} 50%{background-position:100% 50%} 100%{background-position:0% 50%}}
@keyframes floaty {50% {transform:translateY(-35px) rotate(15deg);}}
html, .stApp, h1, h2, h3 {font-family:'Sora',sans-serif;}
.stApp {background:
    radial-gradient(circle at 8% 20%,#C4B5FD 0 130px,transparent 132px),
    radial-gradient(circle at 93% 35%,#F9A8D4 0 160px,transparent 162px),
    radial-gradient(circle at 5% 80%,#FCD34D 0 110px,transparent 112px),
    radial-gradient(circle at 92% 90%,#67E8F9 0 140px,transparent 142px),
    radial-gradient(#7C3AED33 2px,transparent 2px) 0 0/26px 26px,
    linear-gradient(135deg,#FEF3C7,#FCE7F3,#E0E7FF,#CCFBF1);
    background-attachment:fixed;}
.float {position:fixed;font-size:3.5rem;opacity:.55;pointer-events:none;
        animation:floaty 6s ease-in-out infinite;}
header[data-testid="stHeader"] {background:transparent;}
.block-container {max-width:980px;}
.hero {display:flex;flex-wrap:wrap;gap:24px;align-items:center;padding:44px 36px;
       border-radius:28px;color:#fff;box-shadow:0 24px 50px #6D28D944;
       background:linear-gradient(-45deg,#7C3AED,#DB2777,#F97316,#2563EB);
       background-size:300% 300%;animation:flow 8s ease infinite;}
.left {flex:1 1 320px;}
.left b {display:block;font-size:2.6rem;line-height:1.15;font-weight:800;}
.demo {background:#fff;color:#1E1B4B;border-radius:20px;padding:22px 30px;
       text-align:center;transform:rotate(3deg);margin:auto;}
.demo strong {display:block;font-size:3.4rem;color:#DB2777;}
.cards {display:flex;flex-wrap:wrap;gap:14px;margin:26px 0;justify-content:center;}
.card {border-radius:20px;padding:18px;color:#fff;text-align:center;
       box-shadow:0 10px 24px #1E1B4B22;}
.step {flex:1 1 200px;}
.job {flex:1 1 150px;font-weight:700;}
.job span {display:block;font-size:4rem;line-height:1.3;}
.card b {display:block;font-size:1.15rem;}
.c1 {background:linear-gradient(135deg,#7C3AED,#4F46E5);}
.c2 {background:linear-gradient(135deg,#EC4899,#BE185D);}
.c3 {background:linear-gradient(135deg,#F59E0B,#EA580C);}
.c4 {background:linear-gradient(135deg,#10B981,#047857);}
[data-testid="stFileUploaderDropzone"] {background:#EDE9FE;border:3px dashed #7C3AED;border-radius:18px;}
.stTextArea textarea {background:#FDF2F8;border:2px solid #EC4899;}
.stTextInput input {background:#ECFEFF;border:2px solid #0891B2;}
.stButton button, .stDownloadButton button {width:100%;border:none;border-radius:14px;
    padding:.8rem;color:#fff;font-weight:700;
    background:linear-gradient(90deg,#6D28D9,#DB2777,#F97316);}
h3 {color:#6D28D9 !important;}
.ring {width:170px;height:170px;border-radius:50%;margin:20px auto;display:grid;place-items:center;}
.score {width:132px;height:132px;border-radius:50%;background:#fff;display:grid;
        place-items:center;font-size:2.3rem;font-weight:800;color:#1E1B4B;}
.chip {display:inline-block;padding:6px 14px;margin:4px;border-radius:999px;}
.ok {background:#D1FAE5;color:#065F46;} .no {background:#FEE2E2;color:#991B1B;}
@media (max-width:1100px) {.float {display:none;}}
@media (prefers-reduced-motion:reduce) {.float,.hero {animation:none;}}
.stApp {background:
    radial-gradient(circle at 8% 20%,#4C1D95 0 130px,transparent 132px),
    radial-gradient(circle at 93% 35%,#831843 0 160px,transparent 162px),
    radial-gradient(circle at 5% 80%,#78350F 0 110px,transparent 112px),
    radial-gradient(circle at 92% 90%,#164E63 0 140px,transparent 142px),
    radial-gradient(#A78BFA33 2px,transparent 2px) 0 0/26px 26px,
    #0B1026;
    background-attachment:fixed;}
[data-testid="stWidgetLabel"] p, [data-testid="stMarkdownContainer"] p,
[data-testid="stCaptionContainer"] p, h2 {color:#F1F5F9 !important;}
h3 {color:#FDE68A !important;}
</style>
<div class="float" style="left:4%;top:15%">📄</div>
<div class="float" style="right:5%;top:22%;animation-delay:1s">💼</div>
<div class="float" style="left:7%;top:48%;animation-delay:2s">🎓</div>
<div class="float" style="right:6%;top:55%;animation-delay:3s">🚀</div>
<div class="float" style="left:3%;bottom:10%;animation-delay:4s">⭐</div>
<div class="float" style="right:4%;bottom:12%;animation-delay:5s">🏆</div>
<div class="hero">
<div style="font-size:1.4rem;font-weight:800;color:#FDE68A">🚀 ResumeBoost AI</div>
  <div class="left"><b>Check your resume before they do</b>
  <p>See what the job asks for and what your resume is missing. For any job.</p></div>
  <div class="demo">Sample score<strong>82%</strong>Job match</div>
</div>
<div class="cards">
  <div class="card step c1"><b>1. Upload</b>Add your PDF or DOCX resume.</div>
  <div class="card step c2"><b>2. Paste</b>Copy the job ad into the box.</div>
  <div class="card step c3"><b>3. Improve</b>Fix what is missing.</div>
</div>
<div class="cards">
  <div class="card job c1"><span>👨‍💻</span>IT</div>
  <div class="card job c2"><span>👩‍🎨</span>Design</div>
  <div class="card job c4"><span>👩‍⚕️</span>Healthcare</div>
  <div class="card job c3"><span>👷</span>Engineering</div>
  <div class="card job c2"><span>👩‍🏫</span>Teaching</div>
  <div class="card job c4"><span>👨‍💼</span>Sales</div>
  <div class="card job c1"><span>🧮</span>Accounts</div>
  <div class="card job c3"><span>👨‍🍳</span>Hotel</div>
</div>""", unsafe_allow_html=True)


def read_resume(file):
    if file.name.lower().endswith(".pdf"):
        with pdfplumber.open(file) as pdf:
            return "\n".join(page.extract_text() or "" for page in pdf.pages)
    d = docx.Document(file)
    cells = [c.text for t in d.tables for r in t.rows for c in r.cells]
    return "\n".join([p.text for p in d.paragraphs] + cells)


def has(term, text):
    return re.search(rf"(?<!\w){re.escape(term)}(?!\w)", text) is not None


def keywords(jd, extra):
    jd = jd.lower()
    found = [s for s in SKILLS if has(s, jd)]
    used = {w for s in found for w in s.split()}
    words = [w.strip(".") for w in re.findall(r"[a-z][a-z0-9+#.]{2,}", jd)]
    common = Counter(w for w in words
                     if w not in ENGLISH_STOP_WORDS and w not in FILLER and w not in used)
    mine = [s.strip().lower() for s in extra.split(",") if s.strip()]
    return list(dict.fromkeys(mine + found + [w for w, _ in common.most_common(15) if w]))


def chips(items, style):
    html = "".join(f'<span class="chip {style}">{escape(i)}</span>' for i in items)
    st.markdown(html or "None", unsafe_allow_html=True)


file = st.file_uploader("Your resume (PDF or DOCX)", type=["pdf", "docx"])
jd = st.text_area("Job description", height=180, placeholder="Paste the full job ad here")
extra = st.text_input("Must-have skills (optional, separate with commas)")

if st.button("Analyze resume", type="primary"):
    if not file:
        st.warning("Upload your resume first.")
        st.stop()
    try:
        text = read_resume(file)
    except Exception:
        st.error("This file could not be opened. Save it again as PDF or DOCX and retry.")
        st.stop()
    if not text.strip():
        st.error("No text found. Scanned or photo resumes do not work. Use a typed PDF.")
        st.stop()

    low = text.lower()
    checks = {
        "Email address": bool(re.search(r"[\w.+-]+@[\w.-]+\.\w+", text)),
        "Phone number": bool(re.search(r"\+?\d[\d\s-]{8,13}\d", text)),
        "Education section": any(has(w, low) for w in ("education", "qualification", "academic")),
        "Skills section": has("skills", low),
        "Experience or projects": any(has(w, low) for w in ("experience", "projects", "project", "internship")),
        "Results with numbers (e.g. 20%)": bool(re.search(r"\d+\s?(%|\+)", text)),
        "Good length (200 to 900 words)": 200 <= len(text.split()) <= 900,
    }
    health = round(100 * sum(checks.values()) / len(checks))

    terms = keywords(jd, extra)
    matched = [t for t in terms if has(t, low)]
    missing = [t for t in terms if t not in matched]
    score = round(100 * len(matched) / len(terms)) if terms else health
    label = "Job match" if terms else "Resume health"
    color = "#059669" if score >= 70 else "#F59E0B" if score >= 40 else "#DC2626"

    st.markdown(f'<div class="ring" style="background:conic-gradient({color} {score}%,#E2E8F0 0)">'
                f'<div class="score">{score}%</div></div>'
                f'<h3 style="text-align:center">{label}</h3>', unsafe_allow_html=True)

    if terms:
        st.subheader("Found in your resume")
        chips(matched, "ok")
        st.subheader("Missing from your resume")
        chips(missing, "no")
        st.caption("Add only the skills you really have.")

    st.subheader(f"Resume checklist: {health}%")
    for name, ok in checks.items():
        st.write(("✅ " if ok else "❌ ") + name)

    report = (f"{label}: {score}%\nResume checklist: {health}%\n\n"
              f"Found: {', '.join(matched)}\nMissing: {', '.join(missing)}\n\nTo fix: "
              + ", ".join(n for n, ok in checks.items() if not ok))
    st.download_button("Download report", report, "resume_report.txt")