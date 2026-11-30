"""
Student Performance Analytics & Academic Intelligence Platform
AI-Powered · v4.0 · Full-Stack Upgrade
"""
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import os, json, re, io
from datetime import datetime, date
from collections import defaultdict

# ── Optional heavy imports with graceful fallback ─────────────────────────────
try:
    from sklearn.linear_model import LinearRegression, Ridge
    from sklearn.ensemble import RandomForestRegressor, GradientBoostingRegressor
    from sklearn.preprocessing import StandardScaler
    from sklearn.model_selection import cross_val_score
    from sklearn.metrics import mean_absolute_error
    SK_OK = True
except ImportError:
    SK_OK = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib import colors as rl_colors
    RL_OK = True
except ImportError:
    RL_OK = False

try:
    import xlsxwriter
    XL_OK = True
except ImportError:
    XL_OK = False

# ══════════════════════════════════════════════════════════════════════════════
# PAGE CONFIG
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="AcademIQ — Student Intelligence Platform",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ══════════════════════════════════════════════════════════════════════════════
# CONSTANTS & COLOUR PALETTE
# ══════════════════════════════════════════════════════════════════════════════
PASS_MARK   = 35
GRADE_BOUNDS = [(90,"A"),(80,"B"),(70,"C"),(50,"D"),(35,"E"),(0,"F")]
SAMPLE_PATH  = os.path.join(os.path.dirname(__file__), "sample_students.csv")

SUBJECT_COLS = ["Math","Physics","Chemistry","English","ComputerScience"]

C = {
    "purple":"#A855F7","blue":"#3B82F6","green":"#22C55E",
    "amber":"#F59E0B","red":"#EF4444","pink":"#EC4899",
    "teal":"#14B8A6","indigo":"#6366F1","white":"#FFFFFF","gray":"#B3B3B3",
    "bg":"#050508","card":"#0F0F1C","border":"rgba(255,255,255,0.07)",
    "A":"#22C55E","B":"#3B82F6","C":"#F59E0B","D":"#F97316","E":"#A855F7","F":"#EF4444",
}
PALETTE = ["#A855F7","#3B82F6","#22C55E","#EC4899","#F59E0B","#14B8A6","#F97316","#6366F1"]

# ══════════════════════════════════════════════════════════════════════════════
# CURRICULUM CONFIG  (department → semester → subjects)
# ══════════════════════════════════════════════════════════════════════════════
CURRICULUM = {
    "Computer Science": {
        1: ["Mathematics I","Physics","English","Programming Fundamentals","Digital Logic"],
        2: ["Mathematics II","Data Structures","OOP","Electronics","Communication Skills"],
        3: ["Algorithms","Database Systems","Math","Computer Networks","Operating Systems"],
        4: ["Compiler Design","Software Engineering","English","ComputerScience","AI Basics"],
        5: ["Machine Learning","Cloud Computing","Math","Physics","Information Security"],
        6: ["Deep Learning","Big Data","Chemistry","English","Mobile Development"],
        7: ["Capstone Project","Elective I","Elective II","English","ComputerScience"],
        8: ["Thesis","Industry Internship","Math","Physics","Chemistry"],
    },
    "Electronics": {
        1: ["Mathematics I","Physics","English","Basic Electronics","Workshop"],
        2: ["Mathematics II","Circuits","Signals","Chemistry","Communication Skills"],
        3: ["Math","Physics","Chemistry","English","Digital Electronics"],
        4: ["VLSI","Microprocessors","Control Systems","Electromagnetics","ComputerScience"],
        5: ["Embedded Systems","Signal Processing","Math","Physics","English"],
        6: ["Power Electronics","Communication Systems","Chemistry","English","ComputerScience"],
        7: ["Capstone","Elective I","Math","Physics","Chemistry"],
        8: ["Thesis","Internship","Math","Physics","English"],
    },
    "Mechanical": {
        1: ["Mathematics I","Physics","Chemistry","Engineering Drawing","Workshop"],
        2: ["Mathematics II","Thermodynamics","Materials Science","English","Mechanics"],
        3: ["Math","Physics","Chemistry","English","Fluid Mechanics"],
        4: ["Heat Transfer","Manufacturing","Machine Design","ComputerScience","English"],
        5: ["CAD/CAM","Dynamics","Math","Physics","Chemistry"],
        6: ["Robotics","Industrial Engineering","English","ComputerScience","Math"],
        7: ["Capstone","Elective I","Math","Physics","Chemistry"],
        8: ["Thesis","Internship","English","ComputerScience","Math"],
    },
    "Civil": {
        1: ["Mathematics I","Physics","Chemistry","Surveying","English"],
        2: ["Mathematics II","Structural Analysis","Soil Mechanics","English","ComputerScience"],
        3: ["Math","Physics","Chemistry","English","Fluid Mechanics"],
        4: ["Concrete Technology","Transportation","Environmental Engg","ComputerScience","English"],
        5: ["Geotechnical Engg","Construction Management","Math","Physics","Chemistry"],
        6: ["Bridge Design","Irrigation","English","ComputerScience","Math"],
        7: ["Capstone","Elective I","Math","Physics","Chemistry"],
        8: ["Thesis","Internship","English","ComputerScience","Math"],
    },
    "Information Technology": {
        1: ["Mathematics I","Physics","English","IT Fundamentals","Digital Logic"],
        2: ["Mathematics II","Web Technologies","Database","Chemistry","Communication"],
        3: ["Math","Physics","Chemistry","English","ComputerScience"],
        4: ["Networks","Cyber Security","Software Testing","English","ComputerScience"],
        5: ["Math","Physics","Chemistry","English","ComputerScience"],
        6: ["Data Analytics","Cloud Services","AI Applications","English","ComputerScience"],
        7: ["Capstone","Elective I","Math","Physics","Chemistry"],
        8: ["Thesis","Internship","English","ComputerScience","Math"],
    },
}

def get_subjects_for(dept, sem):
    dept_map = CURRICULUM.get(dept, {})
    subjects = dept_map.get(int(sem), SUBJECT_COLS)
    # Always ensure exactly 5 entries mapping to our data columns
    if len(subjects) < 5:
        subjects = subjects + SUBJECT_COLS[len(subjects):]
    return subjects[:5]


# ══════════════════════════════════════════════════════════════════════════════
# QUIZ BANK
# ══════════════════════════════════════════════════════════════════════════════
QUIZ_BANK = {
    "Math": [
        {"q":"What is the derivative of x²?","opts":["2x","x","2","x²"],"ans":0,"exp":"Power rule: d/dx(xⁿ) = nxⁿ⁻¹, so d/dx(x²) = 2x."},
        {"q":"What is ∫2x dx?","opts":["x²+C","2x²+C","x+C","2+C"],"ans":0,"exp":"Reverse power rule: ∫2x dx = x² + C."},
        {"q":"Solve: 2x + 3 = 11","opts":["x=4","x=3","x=5","x=7"],"ans":0,"exp":"2x = 8 → x = 4."},
        {"q":"What is sin²θ + cos²θ?","opts":["1","0","sinθ","2"],"ans":0,"exp":"Pythagorean identity: sin²θ + cos²θ = 1."},
        {"q":"log(100) base 10 = ?","opts":["2","10","1","100"],"ans":0,"exp":"10² = 100, so log₁₀(100) = 2."},
        {"q":"Eigenvalues of [[2,0],[0,3]] are?","opts":["2 and 3","1 and 6","0 and 5","2 and 2"],"ans":0,"exp":"Diagonal matrices have eigenvalues equal to their diagonal entries."},
    ],
    "Physics": [
        {"q":"Unit of force in SI system?","opts":["Newton","Joule","Pascal","Watt"],"ans":0,"exp":"Force = mass × acceleration; unit is Newton (N = kg·m/s²)."},
        {"q":"Speed of light in vacuum (approx)?","opts":["3×10⁸ m/s","3×10⁶ m/s","3×10¹⁰ m/s","3×10⁴ m/s"],"ans":0,"exp":"c ≈ 2.998 × 10⁸ m/s, commonly rounded to 3×10⁸ m/s."},
        {"q":"Ohm's Law states V = ?","opts":["IR","I/R","I²R","R/I"],"ans":0,"exp":"Voltage = Current × Resistance (V = IR)."},
        {"q":"Which law: F = ma?","opts":["Newton's 2nd","Newton's 1st","Newton's 3rd","Hooke's Law"],"ans":0,"exp":"Newton's Second Law of Motion: Net Force = mass × acceleration."},
        {"q":"Energy stored in a capacitor = ?","opts":["½CV²","CV²","½CV","CV"],"ans":0,"exp":"E = ½CV² where C is capacitance and V is voltage."},
    ],
    "Chemistry": [
        {"q":"Atomic number of Carbon?","opts":["6","12","8","14"],"ans":0,"exp":"Carbon has 6 protons, so atomic number = 6."},
        {"q":"pH of pure water at 25°C?","opts":["7","0","14","1"],"ans":0,"exp":"Pure water is neutral; [H⁺] = [OH⁻] = 10⁻⁷, so pH = 7."},
        {"q":"Avogadro's number (approx)?","opts":["6.022×10²³","6.022×10²⁴","6.022×10²²","6.022×10²⁰"],"ans":0,"exp":"One mole = 6.022 × 10²³ entities (Avogadro's constant)."},
        {"q":"Chemical formula of table salt?","opts":["NaCl","NaOH","KCl","CaCl₂"],"ans":0,"exp":"Sodium chloride (NaCl) is common table salt."},
        {"q":"Hybridisation of carbon in methane (CH₄)?","opts":["sp³","sp²","sp","sp³d"],"ans":0,"exp":"Methane has 4 single bonds; carbon undergoes sp³ hybridisation."},
    ],
    "English": [
        {"q":"Identify the noun: 'The dog barked loudly'","opts":["dog","barked","loudly","The"],"ans":0,"exp":"'Dog' is the subject noun in this sentence."},
        {"q":"Antonym of 'verbose'?","opts":["Concise","Loquacious","Wordy","Elaborate"],"ans":0,"exp":"Verbose means using too many words; concise means brief and clear."},
        {"q":"Passive voice of 'She wrote the letter'?","opts":["The letter was written by her","The letter is written","She had written","Written by her"],"ans":0,"exp":"Passive: Object + 'was/were' + past participle + 'by' + subject."},
        {"q":"Correct spelling?","opts":["Accommodate","Accomodate","Accommadate","Accommodat"],"ans":0,"exp":"'Accommodate' — double 'c' and double 'm'."},
        {"q":"Figure of speech in: 'The world is a stage'","opts":["Metaphor","Simile","Hyperbole","Alliteration"],"ans":0,"exp":"Direct comparison without 'like/as' is a metaphor."},
    ],
    "ComputerScience": [
        {"q":"Time complexity of binary search?","opts":["O(log n)","O(n)","O(n²)","O(1)"],"ans":0,"exp":"Binary search halves the search space each step → O(log n)."},
        {"q":"Which data structure uses LIFO?","opts":["Stack","Queue","Heap","LinkedList"],"ans":0,"exp":"Stack follows Last-In, First-Out (LIFO) ordering."},
        {"q":"What does SQL stand for?","opts":["Structured Query Language","Simple Query Language","Standard Query Logic","Sequential Query Language"],"ans":0,"exp":"SQL = Structured Query Language, used for relational databases."},
        {"q":"Primary key in a database must be?","opts":["Unique and not null","Unique only","Not null only","Foreign key"],"ans":0,"exp":"Primary key must uniquely identify each row and cannot be NULL."},
        {"q":"Which sorting algorithm has best average complexity?","opts":["Merge Sort O(n log n)","Bubble Sort O(n²)","Selection Sort O(n²)","Insertion Sort O(n²)"],"ans":0,"exp":"Merge Sort guarantees O(n log n) in all cases."},
        {"q":"HTTP status code for 'Not Found'?","opts":["404","200","500","301"],"ans":0,"exp":"404 = resource not found on the server."},
    ],
}


# ══════════════════════════════════════════════════════════════════════════════
# PREMIUM CSS  (dark theme, identical structure to v3, extended)
# ══════════════════════════════════════════════════════════════════════════════
def inject_css():
    st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800;900&family=Space+Grotesk:wght@400;500;600;700&display=swap');

*,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
html,body,[data-testid="stAppViewContainer"],[data-testid="stAppViewContainer"]>.main,
[data-testid="stMain"],[data-testid="stMainBlockContainer"],.main .block-container{
  background-color:#050508!important;color:#FFFFFF!important;font-family:'Inter',sans-serif!important;}

[data-testid="stAppViewContainer"]::before{
  content:'';position:fixed;top:0;left:0;right:0;bottom:0;
  background:radial-gradient(ellipse 80% 50% at 20% 10%,rgba(168,85,247,.06) 0%,transparent 60%),
             radial-gradient(ellipse 60% 40% at 80% 80%,rgba(59,130,246,.05) 0%,transparent 55%),
             radial-gradient(ellipse 50% 30% at 50% 50%,rgba(236,72,153,.03) 0%,transparent 50%);
  pointer-events:none;z-index:0;}

[data-testid="stHeader"]{background:transparent!important;}
[data-testid="stToolbar"],[data-testid="stDecoration"],.stDeployButton,footer,#MainMenu{display:none!important;}
.block-container{padding:1.5rem 2.2rem 3rem!important;max-width:100%!important;position:relative;z-index:1;}

/* SIDEBAR */
[data-testid="stSidebar"]{background:#08080f!important;border-right:1px solid rgba(168,85,247,.15)!important;box-shadow:4px 0 30px rgba(0,0,0,.5)!important;}
[data-testid="stSidebar"]>div:first-child{background:#08080f!important;}
[data-testid="stSidebar"] .stRadio>div{gap:3px!important;}
[data-testid="stSidebar"] .stRadio label{background:transparent!important;border-radius:12px!important;padding:11px 16px!important;transition:all .25s!important;border:1px solid transparent!important;display:flex!important;align-items:center!important;width:100%!important;cursor:pointer!important;color:#8A8A9A!important;font-size:13px!important;font-weight:500!important;}
[data-testid="stSidebar"] .stRadio label:hover{background:rgba(168,85,247,.1)!important;border-color:rgba(168,85,247,.25)!important;color:#FFF!important;transform:translateX(3px)!important;}
[data-testid="stSidebar"] .stRadio label[data-checked="true"]{background:linear-gradient(135deg,rgba(168,85,247,.22),rgba(59,130,246,.14))!important;border-color:rgba(168,85,247,.45)!important;color:#FFF!important;box-shadow:0 0 18px rgba(168,85,247,.18)!important;}
[data-testid="stSidebar"] .stButton>button{background:linear-gradient(135deg,#A855F7,#6366F1)!important;color:#FFF!important;border:none!important;border-radius:12px!important;font-weight:700!important;width:100%!important;padding:11px!important;font-size:13px!important;box-shadow:0 4px 20px rgba(168,85,247,.35)!important;transition:all .25s!important;}
[data-testid="stSidebar"] .stButton>button:hover{box-shadow:0 6px 28px rgba(168,85,247,.55)!important;transform:translateY(-2px)!important;}
[data-testid="stSidebar"] [data-baseweb="select"]>div,[data-testid="stSidebar"] .stTextInput input{background:#0F0F1A!important;border:1px solid rgba(168,85,247,.2)!important;border-radius:10px!important;color:#FFF!important;}
[data-testid="stSidebar"] label{color:#6A6A7A!important;font-size:11px!important;}

/* TEXT */
h1,h2,h3,h4,h5,h6,p,span,label,div,[data-testid="stMarkdownContainer"] p{color:#FFFFFF!important;}
.stCaption,small{color:#6A6A7A!important;}

/* INPUTS */
input,textarea,.stTextInput input,.stTextArea textarea,.stNumberInput input{background:#0F0F1A!important;border:1px solid rgba(255,255,255,.08)!important;border-radius:12px!important;color:#FFF!important;font-family:'Inter',sans-serif!important;transition:border-color .2s,box-shadow .2s!important;}
input:focus,textarea:focus{border-color:#A855F7!important;box-shadow:0 0 0 3px rgba(168,85,247,.18)!important;outline:none!important;}
input::placeholder,textarea::placeholder{color:#3A3A4A!important;}

/* SELECTS */
[data-baseweb="select"]>div{background:#0F0F1A!important;border:1px solid rgba(255,255,255,.08)!important;border-radius:12px!important;color:#FFF!important;}
[data-baseweb="select"] span,[data-baseweb="select"] div{color:#FFF!important;}
[data-baseweb="popover"]{background:#0F0F1A!important;border:1px solid rgba(168,85,247,.25)!important;border-radius:14px!important;box-shadow:0 20px 60px rgba(0,0,0,.6)!important;}
[data-baseweb="menu"]{background:#0F0F1A!important;}
[data-baseweb="option"]{background:#0F0F1A!important;color:#FFF!important;border-radius:8px!important;}
[data-baseweb="option"]:hover{background:rgba(168,85,247,.18)!important;}
[data-baseweb="tag"]{background:rgba(168,85,247,.18)!important;border:1px solid rgba(168,85,247,.35)!important;color:#FFF!important;border-radius:8px!important;}

/* BUTTONS */
.stButton>button{background:linear-gradient(135deg,#A855F7,#6366F1)!important;color:#FFF!important;border:none!important;border-radius:12px!important;font-weight:700!important;font-family:'Inter',sans-serif!important;padding:10px 22px!important;letter-spacing:.3px!important;box-shadow:0 4px 18px rgba(168,85,247,.3)!important;transition:all .25s!important;}
.stButton>button:hover{box-shadow:0 8px 30px rgba(168,85,247,.5)!important;transform:translateY(-2px)!important;}
.stButton>button[kind="secondary"]{background:#0F0F1A!important;border:1px solid rgba(168,85,247,.3)!important;box-shadow:none!important;color:#FFF!important;}
.stDownloadButton>button{background:linear-gradient(135deg,rgba(168,85,247,.15),rgba(99,102,241,.12))!important;border:1px solid rgba(168,85,247,.35)!important;color:#FFF!important;border-radius:12px!important;font-weight:600!important;transition:all .25s!important;}
.stDownloadButton>button:hover{background:linear-gradient(135deg,rgba(168,85,247,.28),rgba(99,102,241,.22))!important;box-shadow:0 6px 24px rgba(168,85,247,.35)!important;transform:translateY(-2px)!important;}

/* FORMS */
[data-testid="stForm"]{background:linear-gradient(135deg,rgba(168,85,247,.04),rgba(99,102,241,.03))!important;border:1px solid rgba(168,85,247,.18)!important;border-radius:20px!important;padding:28px!important;box-shadow:0 4px 40px rgba(0,0,0,.3)!important;}
[data-testid="stFormSubmitButton"]>button{background:linear-gradient(135deg,#A855F7,#6366F1)!important;color:#FFF!important;border:none!important;border-radius:12px!important;font-weight:800!important;width:100%!important;padding:14px!important;font-size:15px!important;box-shadow:0 6px 24px rgba(168,85,247,.4)!important;transition:all .25s!important;}

/* DATAFRAMES */
[data-testid="stDataFrame"],[data-testid="stDataFrame"] *{background:#0A0A14!important;color:#FFF!important;border-color:rgba(255,255,255,.06)!important;font-family:'Inter',sans-serif!important;}
[data-testid="stDataFrame"] th{background:rgba(168,85,247,.12)!important;color:#C084FC!important;font-weight:700!important;border-bottom:1px solid rgba(168,85,247,.25)!important;padding:13px 14px!important;font-size:11.5px!important;letter-spacing:.8px!important;text-transform:uppercase!important;}
[data-testid="stDataFrame"] td{color:#E2E2EE!important;border-color:rgba(255,255,255,.04)!important;padding:11px 14px!important;}
[data-testid="stDataFrame"] tr:hover td{background:rgba(168,85,247,.07)!important;}

/* TABS */
.stTabs [data-baseweb="tab-list"]{background:#0A0A14!important;border-radius:14px!important;padding:5px!important;gap:4px!important;border:1px solid rgba(168,85,247,.15)!important;}
.stTabs [data-baseweb="tab"]{background:transparent!important;color:#6A6A8A!important;border-radius:10px!important;border:none!important;font-weight:600!important;padding:9px 22px!important;font-size:13.5px!important;transition:all .25s!important;}
.stTabs [data-baseweb="tab"]:hover{color:#FFF!important;background:rgba(168,85,247,.1)!important;}
.stTabs [aria-selected="true"]{background:linear-gradient(135deg,rgba(168,85,247,.28),rgba(99,102,241,.2))!important;color:#FFF!important;box-shadow:0 0 14px rgba(168,85,247,.22)!important;}
.stTabs [data-baseweb="tab-panel"]{background:transparent!important;padding-top:22px!important;}

/* METRICS */
[data-testid="stMetric"]{background:#0F0F1A!important;border:1px solid rgba(168,85,247,.18)!important;border-radius:16px!important;padding:18px!important;}
[data-testid="stMetricValue"]{color:#FFF!important;}[data-testid="stMetricLabel"]{color:#6A6A8A!important;}[data-testid="stMetricDelta"]{color:#22C55E!important;}

/* EXPANDER */
[data-testid="stExpander"]{background:#0A0A14!important;border:1px solid rgba(168,85,247,.15)!important;border-radius:14px!important;}
details{background:#0A0A14!important;border-radius:14px!important;}
details>summary{color:#FFF!important;background:#0A0A14!important;border-radius:14px!important;padding:13px 18px!important;font-weight:600!important;font-size:14px!important;cursor:pointer!important;}
details>summary:hover{background:rgba(168,85,247,.08)!important;}

/* ALERTS */
[data-testid="stAlert"]{border-radius:14px!important;border-left-width:3px!important;}
[data-testid="stAlert"][data-type="info"]{background:rgba(59,130,246,.08)!important;border-color:#3B82F6!important;}
[data-testid="stAlert"][data-type="success"]{background:rgba(34,197,94,.08)!important;border-color:#22C55E!important;}
[data-testid="stAlert"][data-type="warning"]{background:rgba(245,158,11,.08)!important;border-color:#F59E0B!important;}
[data-testid="stAlert"][data-type="error"]{background:rgba(239,68,68,.08)!important;border-color:#EF4444!important;}
[data-testid="stAlert"] *{color:#FFF!important;}

/* SLIDERS */
[data-testid="stSlider"] [role="slider"]{background:#A855F7!important;}

/* PROGRESS */
[data-testid="stProgressBar"]>div{background:rgba(168,85,247,.15)!important;border-radius:6px!important;}
[data-testid="stProgressBar"]>div>div{background:linear-gradient(90deg,#A855F7,#3B82F6)!important;border-radius:6px!important;}

/* FILE UPLOADER */
[data-testid="stFileUploader"]{background:#0A0A14!important;border:1px dashed rgba(168,85,247,.3)!important;border-radius:14px!important;}
[data-testid="stFileUploader"] *{color:#FFF!important;}

/* SCROLLBAR */
::-webkit-scrollbar{width:5px;height:5px;}::-webkit-scrollbar-track{background:#050508;}
::-webkit-scrollbar-thumb{background:rgba(168,85,247,.3);border-radius:4px;}
::-webkit-scrollbar-thumb:hover{background:#A855F7;}

/* ── CUSTOM COMPONENTS ── */
.hero-banner{background:linear-gradient(135deg,rgba(168,85,247,.12) 0%,rgba(99,102,241,.08) 50%,rgba(59,130,246,.06) 100%);border:1px solid rgba(168,85,247,.22);border-radius:24px;padding:44px 52px;margin-bottom:28px;position:relative;overflow:hidden;}
.hero-banner::before{content:'';position:absolute;top:-60px;right:-60px;width:260px;height:260px;background:radial-gradient(circle,rgba(168,85,247,.18),transparent 70%);border-radius:50%;pointer-events:none;}
.hero-title{font-family:'Space Grotesk',sans-serif;font-size:38px;font-weight:700;line-height:1.15;background:linear-gradient(135deg,#FFF 0%,#C084FC 50%,#818CF8 100%);-webkit-background-clip:text;-webkit-text-fill-color:transparent;background-clip:text;margin-bottom:10px;}
.hero-sub{font-size:14px;color:#8A8AAA!important;-webkit-text-fill-color:#8A8AAA!important;max-width:580px;line-height:1.6;}
.hero-pill{display:inline-flex;align-items:center;gap:7px;background:rgba(168,85,247,.14);border:1px solid rgba(168,85,247,.3);border-radius:50px;padding:6px 16px;font-size:12px;font-weight:600;color:#C084FC;margin-top:20px;animation:pulse-pill 2.5s ease-in-out infinite;}
@keyframes pulse-pill{0%,100%{box-shadow:0 0 0 0 rgba(168,85,247,.25);}50%{box-shadow:0 0 0 8px rgba(168,85,247,0);}}
.hero-dot{width:7px;height:7px;background:#A855F7;border-radius:50%;animation:blink 1.4s infinite;}
@keyframes blink{0%,100%{opacity:1}50%{opacity:.3}}

.kpi-card{background:linear-gradient(145deg,#0F0F1C,#0A0A14);border:1px solid rgba(255,255,255,.07);border-radius:18px;padding:22px 20px 18px;position:relative;overflow:hidden;transition:all .3s cubic-bezier(.4,0,.2,1);cursor:default;}
.kpi-card::before{content:'';position:absolute;top:0;left:0;right:0;height:2px;border-radius:18px 18px 0 0;background:var(--kpi-color,#A855F7);opacity:.8;}
.kpi-card::after{content:'';position:absolute;top:-50px;right:-50px;width:120px;height:120px;border-radius:50%;background:radial-gradient(circle,var(--kpi-color,#A855F7),transparent 70%);opacity:.08;transition:opacity .3s;}
.kpi-card:hover{border-color:var(--kpi-color,#A855F7);box-shadow:0 0 0 1px var(--kpi-color,#A855F7),0 8px 40px rgba(0,0,0,.4);transform:translateY(-4px);}
.kpi-card:hover::after{opacity:.18;}
.kpi-icon{width:40px;height:40px;border-radius:10px;margin-bottom:14px;display:flex;align-items:center;justify-content:center;font-size:18px;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.06);}
.kpi-label{font-size:10.5px;font-weight:700;color:#5A5A7A;text-transform:uppercase;letter-spacing:1.2px;margin-bottom:6px;}
.kpi-value{font-family:'Space Grotesk',sans-serif;font-size:32px;font-weight:700;color:#FFF;line-height:1.05;margin-bottom:6px;}
.kpi-sub{font-size:11.5px;color:#4A4A6A;}

.sec-hdr{display:flex;align-items:center;gap:14px;margin:32px 0 18px;padding-bottom:14px;border-bottom:1px solid rgba(255,255,255,.05);}
.sec-hdr-bar{width:3px;height:26px;border-radius:3px;background:linear-gradient(180deg,#A855F7,#6366F1);flex-shrink:0;}
.sec-hdr-title{font-family:'Space Grotesk',sans-serif;font-size:19px;font-weight:700;color:#FFF;}
.sec-hdr-badge{margin-left:auto;font-size:11px;font-weight:700;color:#A855F7;background:rgba(168,85,247,.1);border:1px solid rgba(168,85,247,.25);padding:4px 14px;border-radius:20px;}

.box-info{background:linear-gradient(135deg,rgba(59,130,246,.1),rgba(59,130,246,.04));border:1px solid rgba(59,130,246,.25);border-left:3px solid #3B82F6;border-radius:14px;padding:16px 20px;color:#FFF;font-size:14px;margin:10px 0;line-height:1.65;}
.box-success{background:linear-gradient(135deg,rgba(34,197,94,.1),rgba(34,197,94,.04));border:1px solid rgba(34,197,94,.25);border-left:3px solid #22C55E;border-radius:14px;padding:16px 20px;color:#FFF;font-size:14px;margin:10px 0;}
.box-warn{background:linear-gradient(135deg,rgba(245,158,11,.1),rgba(245,158,11,.04));border:1px solid rgba(245,158,11,.25);border-left:3px solid #F59E0B;border-radius:14px;padding:16px 20px;color:#FFF;font-size:14px;margin:10px 0;}
.box-danger{background:linear-gradient(135deg,rgba(239,68,68,.1),rgba(239,68,68,.04));border:1px solid rgba(239,68,68,.25);border-left:3px solid #EF4444;border-radius:14px;padding:16px 20px;color:#FFF;font-size:14px;margin:10px 0;}

.b-pass{background:rgba(34,197,94,.14);color:#4ADE80;border:1px solid rgba(34,197,94,.28);padding:3px 12px;border-radius:20px;font-size:11.5px;font-weight:700;white-space:nowrap;}
.b-fail{background:rgba(239,68,68,.14);color:#F87171;border:1px solid rgba(239,68,68,.28);padding:3px 12px;border-radius:20px;font-size:11.5px;font-weight:700;white-space:nowrap;}
.b-warn{background:rgba(245,158,11,.14);color:#FCD34D;border:1px solid rgba(245,158,11,.28);padding:3px 12px;border-radius:20px;font-size:11.5px;font-weight:700;white-space:nowrap;}
.b-grade{background:rgba(168,85,247,.14);color:#C084FC;border:1px solid rgba(168,85,247,.28);padding:3px 12px;border-radius:20px;font-size:11.5px;font-weight:700;white-space:nowrap;}
.b-blue{background:rgba(59,130,246,.14);color:#93C5FD;border:1px solid rgba(59,130,246,.28);padding:3px 12px;border-radius:20px;font-size:11.5px;font-weight:700;white-space:nowrap;}

.sup-card{background:linear-gradient(145deg,#0F0F1C,#0C0C18);border:1px solid rgba(245,158,11,.12);border-radius:20px;padding:24px 26px;margin-bottom:16px;transition:all .3s;position:relative;overflow:hidden;}
.sup-card::before{content:'';position:absolute;top:0;left:0;right:0;height:1px;background:linear-gradient(90deg,transparent,rgba(245,158,11,.4),transparent);}
.sup-card:hover{border-color:rgba(245,158,11,.3);box-shadow:0 8px 40px rgba(0,0,0,.4);transform:translateY(-2px);}
.sup-name{font-size:17px;font-weight:700;color:#FFF;margin-bottom:4px;font-family:'Space Grotesk',sans-serif;}
.sup-meta{font-size:12px;color:#5A5A7A;margin-bottom:16px;}
.sup-stats{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:16px;}
.sup-stat{background:rgba(255,255,255,.04);border:1px solid rgba(255,255,255,.06);border-radius:12px;padding:10px 16px;text-align:center;min-width:90px;}
.sup-stat-val{font-size:20px;font-weight:700;font-family:'Space Grotesk',sans-serif;}
.sup-stat-lbl{font-size:10px;color:#5A5A7A;text-transform:uppercase;letter-spacing:.5px;margin-top:2px;}
.rec-row{display:flex;align-items:flex-start;gap:10px;background:rgba(168,85,247,.06);border-left:2px solid rgba(168,85,247,.5);border-radius:0 10px 10px 0;padding:9px 14px;margin:5px 0;font-size:13px;line-height:1.55;}
.rec-dot{width:7px;height:7px;min-width:7px;border-radius:50%;background:#A855F7;margin-top:5px;}

.chat-bubble-user{background:linear-gradient(135deg,rgba(168,85,247,.2),rgba(99,102,241,.15));border:1px solid rgba(168,85,247,.3);border-radius:18px 18px 4px 18px;padding:12px 18px;margin:8px 0;font-size:14px;max-width:80%;margin-left:auto;}
.chat-bubble-ai{background:linear-gradient(135deg,rgba(59,130,246,.12),rgba(59,130,246,.06));border:1px solid rgba(59,130,246,.25);border-radius:18px 18px 18px 4px;padding:12px 18px;margin:8px 0;font-size:14px;max-width:88%;line-height:1.7;}
.chat-label-user{text-align:right;font-size:10px;color:#6A6A8A;margin-bottom:3px;}
.chat-label-ai{font-size:10px;color:#6A6A8A;margin-bottom:3px;}

.quiz-opt{background:#0F0F1A;border:1px solid rgba(255,255,255,.08);border-radius:12px;padding:12px 18px;margin:6px 0;cursor:pointer;transition:all .2s;font-size:14px;}
.quiz-opt:hover{border-color:#A855F7;background:rgba(168,85,247,.1);}
.quiz-correct{background:rgba(34,197,94,.12);border-color:#22C55E;}
.quiz-wrong{background:rgba(239,68,68,.12);border-color:#EF4444;}

.goal-card{background:linear-gradient(145deg,#0F0F1C,#0A0A14);border:1px solid rgba(59,130,246,.2);border-radius:18px;padding:20px 24px;margin:12px 0;position:relative;}
.goal-card:hover{border-color:rgba(59,130,246,.4);transform:translateY(-2px);}

.twin-section{background:#0A0A14;border:1px solid rgba(168,85,247,.15);border-radius:16px;padding:20px 24px;margin:12px 0;}

.pg-hdr{margin-bottom:24px;}
.pg-hdr-title{font-family:'Space Grotesk',sans-serif;font-size:30px;font-weight:700;background:linear-gradient(135deg,#FFF 20%,#C084FC 80%);-webkit-background-clip:text;-webkit-text-fill-color:transparent;background-clip:text;margin-bottom:5px;line-height:1.2;}
.pg-hdr-sub{font-size:13.5px;color:#5A5A7A!important;-webkit-text-fill-color:#5A5A7A!important;line-height:1.5;}

.sb-logo{padding:28px 18px 22px;border-bottom:1px solid rgba(255,255,255,.05);margin-bottom:6px;}
.sb-logo-ring{width:50px;height:50px;border-radius:15px;margin-bottom:14px;background:linear-gradient(135deg,#A855F7,#6366F1);display:flex;align-items:center;justify-content:center;font-size:24px;box-shadow:0 6px 24px rgba(168,85,247,.45);}
.sb-logo-name{font-size:12px;font-weight:800;color:#FFF;letter-spacing:2px;text-transform:uppercase;}
.sb-logo-tag{font-size:10px;color:#6A3FA0;letter-spacing:.5px;margin-top:3px;}
.sb-section-lbl{font-size:9.5px;font-weight:700;color:#3A3A5A;letter-spacing:2px;text-transform:uppercase;margin:4px 0 10px;padding:0 4px;}
.sb-source{background:rgba(168,85,247,.07);border:1px solid rgba(168,85,247,.18);border-radius:12px;padding:12px 14px;margin-top:14px;}

.dark-div{border:none;border-top:1px solid rgba(255,255,255,.05);margin:24px 0;}
.insight-card{border-radius:14px;padding:16px 18px;font-size:13.5px;line-height:1.6;border:1px solid;transition:all .25s;}
.insight-card:hover{transform:translateY(-2px);}

.grade-grid{display:grid;grid-template-columns:repeat(6,1fr);gap:10px;margin-bottom:14px;}
.grade-cell{background:#0A0A14;border:1px solid rgba(255,255,255,.06);border-radius:14px;padding:16px 10px;text-align:center;transition:all .25s;}
.grade-cell:hover{transform:translateY(-3px);border-color:rgba(168,85,247,.3);}
.grade-letter{font-size:30px;font-weight:800;font-family:'Space Grotesk',sans-serif;}
.grade-range{font-size:11.5px;color:#5A5A7A;margin-top:4px;}
.grade-desc{font-size:10px;color:#3A3A5A;margin-top:3px;}

.warn-badge-high{background:rgba(239,68,68,.15);color:#F87171;border:1px solid rgba(239,68,68,.3);padding:4px 12px;border-radius:20px;font-size:11px;font-weight:700;}
.warn-badge-med{background:rgba(245,158,11,.15);color:#FCD34D;border:1px solid rgba(245,158,11,.3);padding:4px 12px;border-radius:20px;font-size:11px;font-weight:700;}
.warn-badge-low{background:rgba(59,130,246,.15);color:#93C5FD;border:1px solid rgba(59,130,246,.3);padding:4px 12px;border-radius:20px;font-size:11px;font-weight:700;}
</style>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# CORE DATA FUNCTIONS
# ══════════════════════════════════════════════════════════════════════════════
def assign_grade(avg):
    for t, g in GRADE_BOUNDS:
        if avg >= t: return g
    return "F"

def needs_support(row):
    return (len(row["FailedSubjects"]) > 0 or row["Attendance"] < 75
            or row["AvgMarks"] < 50 or row["AssignmentScore"] < 40)

def support_reasons(row):
    r = []
    if len(row["FailedSubjects"]) > 0: r.append(f"Failed: {', '.join(row['FailedSubjects'])}")
    if row["Attendance"] < 75:          r.append(f"Low attendance ({row['Attendance']:.1f}%)")
    if row["AvgMarks"] < 50:            r.append(f"Low avg marks ({row['AvgMarks']:.1f})")
    if row["AssignmentScore"] < 40:     r.append(f"Low assignment ({row['AssignmentScore']:.1f})")
    return "; ".join(r) if r else "None"

def warning_priority(row):
    score = 0
    if len(row["FailedSubjects"]) > 0:   score += 3
    if row["Attendance"] < 60:            score += 3
    elif row["Attendance"] < 75:          score += 2
    if row["AvgMarks"] < 35:              score += 3
    elif row["AvgMarks"] < 50:            score += 2
    if row["AssignmentScore"] < 30:       score += 2
    elif row["AssignmentScore"] < 40:     score += 1
    if score >= 6:   return "High"
    elif score >= 3: return "Medium"
    return "Low"

def get_recommendations(row):
    recs = []
    if len(row["FailedSubjects"]) > 0:
        recs.append(f"Focus on failed subjects: <strong>{', '.join(row['FailedSubjects'])}</strong> — seek tutoring and extra practice.")
    if row["Attendance"] < 75:
        recs.append(f"Attendance is only <strong>{row['Attendance']:.1f}%</strong> (below 75%) — regular attendance is critical.")
    if row["AvgMarks"] < 50:
        recs.append("Average marks below 50 — revise core topics and practice past papers consistently.")
    if row["AssignmentScore"] < 40:
        recs.append("Assignment score is low — completing all assignments improves internal marks significantly.")
    if row["StudyHours"] < 3:
        recs.append(f"Study hours (<strong>{row['StudyHours']}h/day</strong>) are low — aim for at least 4–5 hours daily.")
    if row["AvgMarks"] >= 80:
        recs.append("Excellent performance! Consider advanced topics or competitive exam preparation.")
    if not recs:
        recs.append("Performance is satisfactory. Maintain consistent effort and keep improving!")
    return recs

def validate_and_clean(df):
    warns = []
    df = df.copy()
    df.columns = [c.strip() for c in df.columns]
    req = ["StudentID","Name","Department","Semester"] + SUBJECT_COLS + ["Attendance","StudyHours","AssignmentScore"]
    miss = [c for c in req if c not in df.columns]
    if miss: raise ValueError(f"Missing columns: {', '.join(miss)}")
    dupes = df[df["StudentID"].duplicated()]["StudentID"].tolist()
    if dupes:
        warns.append(f"Duplicate IDs removed: {dupes}")
        df = df.drop_duplicates(subset="StudentID", keep="first")
    nmiss = df.isnull().sum().sum()
    if nmiss > 0:
        warns.append(f"{nmiss} missing values filled with column median.")
        for col in SUBJECT_COLS + ["Attendance","StudyHours","AssignmentScore"]:
            df[col] = pd.to_numeric(df[col], errors="coerce")
            df[col] = df[col].fillna(df[col].median())
    for col in SUBJECT_COLS + ["Attendance","StudyHours","AssignmentScore"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    for col in SUBJECT_COLS + ["AssignmentScore"]:
        df[col] = df[col].clip(0, 100)
    df["Attendance"]  = df["Attendance"].clip(0, 100)
    df["StudyHours"]  = df["StudyHours"].clip(0, 24)
    df["Semester"]    = pd.to_numeric(df["Semester"], errors="coerce").fillna(1).astype(int)
    return df, warns

def compute_derived(df):
    df = df.copy()
    df["AvgMarks"]       = df[SUBJECT_COLS].mean(axis=1).round(2)
    df["MinMark"]        = df[SUBJECT_COLS].min(axis=1)
    df["MaxMark"]        = df[SUBJECT_COLS].max(axis=1)
    df["FailedSubjects"] = df[SUBJECT_COLS].apply(lambda r: [s for s in SUBJECT_COLS if r[s] < PASS_MARK], axis=1)
    df["PassStatus"]     = df["FailedSubjects"].apply(lambda fs: "Pass" if not fs else "Fail")
    df["Grade"]          = df["AvgMarks"].apply(assign_grade)
    df["NeedsSupport"]   = df.apply(needs_support, axis=1)
    df["SupportReasons"] = df.apply(support_reasons, axis=1)
    df["WarnPriority"]   = df.apply(warning_priority, axis=1)
    return df

def load_data_into_state(raw, source):
    cleaned, warns = validate_and_clean(raw)
    st.session_state.df_raw    = raw
    st.session_state.df        = compute_derived(cleaned)
    st.session_state.data_source = source
    return warns

def apply_filters(df, depts, sems, name):
    f = df.copy()
    if depts: f = f[f["Department"].isin(depts)]
    if sems:  f = f[f["Semester"].isin(sems)]
    if name:  f = f[f["Name"].str.contains(name, case=False, na=False)]
    return f

def init_state():
    defaults = {
        "df_raw": None, "df": None, "data_source": None,
        "role": None, "logged_in": False, "user_id": None,
        "chat_history": [],
        "quiz_state": {},
        "goals": {},
        "quiz_history": [],
        # Data Generator state
        "dg_preview":    None,   # DataFrame of last generated batch (not yet saved)
        "dg_saved":      False,  # whether preview has been committed
        "dg_seed":       42,
        "dg_config":     {},
        "dg_history":    [],     # list of generation summaries
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

def get_df():
    return st.session_state.df if st.session_state.df is not None else pd.DataFrame()

# ══════════════════════════════════════════════════════════════════════════════
# ML ENGINE
# ══════════════════════════════════════════════════════════════════════════════
def ml_predict_performance(df, student_row):
    """
    Predict next exam scores using the class data as training set.
    Returns dict with predictions, confidence, and feature importance.
    """
    result = {
        "available": False,
        "reason": "Insufficient data for prediction.",
        "predictions": {},
        "confidence": 0,
        "risk_level": "Unknown",
        "risk_score": 0,
        "improvement": 0,
        "factors": [],
    }

    if not SK_OK:
        result["reason"] = "scikit-learn not installed. Run: pip install scikit-learn"
        return result

    if len(df) < 10:
        result["reason"] = f"Need at least 10 students for training (have {len(df)}). Load sample data."
        return result

    # Features for regression
    features = ["Attendance", "StudyHours", "AssignmentScore"] + SUBJECT_COLS
    target_cols = SUBJECT_COLS

    X_train = df[features].values
    predictions = {}
    confidences = []
    importance_map = {}

    scaler = StandardScaler()
    X_scaled = scaler.fit_transform(X_train)
    student_feat = scaler.transform([student_row[features].values])

    for subj in target_cols:
        y = df[subj].values
        model = GradientBoostingRegressor(n_estimators=80, max_depth=3, random_state=42)
        model.fit(X_scaled, y)
        pred = float(np.clip(model.predict(student_feat)[0], 0, 100))

        # Cross-val MAE for confidence
        try:
            cv_scores = cross_val_score(model, X_scaled, y, cv=min(5, len(df)//2),
                                        scoring="neg_mean_absolute_error")
            mae = -cv_scores.mean()
            conf = max(0, min(100, 100 - mae))
        except Exception:
            conf = 60.0

        predictions[subj] = round(pred, 1)
        confidences.append(conf)
        importance_map[subj] = {f: round(float(v), 3) for f, v in zip(features, model.feature_importances_)}

    avg_pred   = np.mean(list(predictions.values()))
    avg_conf   = np.mean(confidences)
    curr_avg   = student_row["AvgMarks"]
    improvement = round(avg_pred - curr_avg, 1)

    # Risk score
    risk_score = 0
    if student_row["Attendance"] < 60:   risk_score += 30
    elif student_row["Attendance"] < 75: risk_score += 15
    if curr_avg < 35:                    risk_score += 35
    elif curr_avg < 50:                  risk_score += 20
    if len(student_row["FailedSubjects"]) > 0: risk_score += 20
    if student_row["AssignmentScore"] < 40:    risk_score += 15
    if student_row["StudyHours"] < 2:          risk_score += 10

    risk_level = "High" if risk_score >= 55 else "Medium" if risk_score >= 30 else "Low"

    # Top factors
    all_imp = defaultdict(float)
    for subj_imp in importance_map.values():
        for f, v in subj_imp.items():
            all_imp[f] += v
    top_factors = sorted(all_imp.items(), key=lambda x: -x[1])[:4]

    result.update({
        "available": True,
        "reason": "Gradient Boosting Regressor trained on class data.",
        "predictions": predictions,
        "avg_predicted": round(avg_pred, 1),
        "confidence": round(avg_conf, 1),
        "risk_level": risk_level,
        "risk_score": risk_score,
        "improvement": improvement,
        "factors": [(f, round(v / len(SUBJECT_COLS), 3)) for f, v in top_factors],
        "current_avg": round(curr_avg, 1),
    })
    return result

def ml_descriptive(df):
    """Return descriptive analytics dict."""
    return {
        "avg_marks": round(df["AvgMarks"].mean(), 2),
        "median_marks": round(df["AvgMarks"].median(), 2),
        "std_marks": round(df["AvgMarks"].std(), 2),
        "pass_rate": round((df["PassStatus"] == "Pass").mean() * 100, 1),
        "avg_attendance": round(df["Attendance"].mean(), 2),
        "avg_study": round(df["StudyHours"].mean(), 2),
        "top_dept": df.groupby("Department")["AvgMarks"].mean().idxmax(),
        "weakest_subject": min(SUBJECT_COLS, key=lambda s: df[s].mean()),
        "best_subject": max(SUBJECT_COLS, key=lambda s: df[s].mean()),
        "grade_dist": df["Grade"].value_counts().to_dict(),
    }

def ml_diagnostic(df, student_row=None):
    """Return diagnostic analytics — correlations and variance explanation."""
    out = {}
    if SK_OK and len(df) >= 10:
        features = ["Attendance","StudyHours","AssignmentScore"]
        for f in features:
            out[f"corr_{f}"] = round(df[f].corr(df["AvgMarks"]), 3)
        # Simple linear regression R²
        from sklearn.linear_model import LinearRegression
        X = df[features].values
        y = df["AvgMarks"].values
        m = LinearRegression().fit(X, y)
        out["r2"] = round(m.score(X, y), 3)
        out["coefs"] = {f: round(c, 3) for f, c in zip(features, m.coef_)}
    else:
        for f in ["Attendance","StudyHours","AssignmentScore"]:
            out[f"corr_{f}"] = round(df[f].corr(df["AvgMarks"]), 3) if len(df) >= 3 else 0
        out["r2"] = None
    out["subject_corrs"] = {s: round(df[s].corr(df["AvgMarks"]), 3) for s in SUBJECT_COLS}
    return out


# ══════════════════════════════════════════════════════════════════════════════
# CHART THEME & HELPERS
# ══════════════════════════════════════════════════════════════════════════════
def DL(title="", h=390):
    return dict(
        title=dict(text=title, font=dict(color="#FFFFFF", size=15, family="Space Grotesk"), x=0.01, y=0.97),
        plot_bgcolor="#070710", paper_bgcolor="#0A0A14",
        font=dict(family="Inter", size=12, color="#6A6A8A"),
        margin=dict(t=55, b=42, l=44, r=22), height=h,
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#CCCCEE"),
                    bordercolor="rgba(255,255,255,0.08)", borderwidth=1),
        xaxis=dict(gridcolor="rgba(255,255,255,0.04)", linecolor="rgba(255,255,255,0.08)",
                   tickfont=dict(color="#6A6A8A"), title_font=dict(color="#8A8AAA"), zeroline=False),
        yaxis=dict(gridcolor="rgba(255,255,255,0.04)", linecolor="rgba(255,255,255,0.08)",
                   tickfont=dict(color="#6A6A8A"), title_font=dict(color="#8A8AAA"), zeroline=False),
    )

def sec(title, badge=None):
    b = f'<span class="sec-hdr-badge">{badge}</span>' if badge else ""
    st.markdown(f'<div class="sec-hdr"><div class="sec-hdr-bar"></div>'
                f'<span class="sec-hdr-title">{title}</span>{b}</div>', unsafe_allow_html=True)

def pghdr(title, sub):
    st.markdown(f'<div class="pg-hdr"><div class="pg-hdr-title">{title}</div>'
                f'<div class="pg-hdr-sub">{sub}</div></div>', unsafe_allow_html=True)

def kpi_row(data):
    cols = st.columns(len(data))
    for col, (label, value, sub, color, icon) in zip(cols, data):
        col.markdown(f"""
        <div class="kpi-card" style="--kpi-color:{color};">
            <div class="kpi-icon">{icon}</div>
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-sub">{sub}</div>
        </div>""", unsafe_allow_html=True)

def divider():
    st.markdown('<hr class="dark-div">', unsafe_allow_html=True)

def _csv_format():
    sec("Required CSV Column Format")
    st.dataframe(pd.DataFrame({
        "Column":  ["StudentID","Name","Department","Semester","Math","Physics",
                    "Chemistry","English","ComputerScience","Attendance","StudyHours","AssignmentScore"],
        "Type":    ["Text","Text","Text","1–10","0–100","0–100","0–100","0–100",
                    "0–100","0–100","0–24","0–100"],
        "Notes":   ["Unique ID","Full name","Dept name","Semester no","Math marks",
                    "Physics marks","Chem marks","English marks","CS marks",
                    "Attendance %","Study hrs/day","Assignment score"],
    }), hide_index=True, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# CHARTS
# ══════════════════════════════════════════════════════════════════════════════
def ch_subject_avg(df):
    avgs = df[SUBJECT_COLS].mean().reset_index(); avgs.columns = ["Subject","Average"]
    fig = go.Figure()
    for i, row in avgs.iterrows():
        fig.add_trace(go.Bar(
            x=[row["Subject"]], y=[row["Average"]], name=row["Subject"],
            marker=dict(color=PALETTE[i % len(PALETTE)], opacity=0.9, line=dict(width=0)),
            text=[f"{row['Average']:.1f}"], textposition="outside",
            textfont=dict(color="#FFFFFF", size=12), showlegend=False,
        ))
    fig.update_layout(**DL("Subject-wise Average Marks"), yaxis_range=[0, 112], barmode="group")
    return fig

def ch_grade_dist(df):
    gc = df["Grade"].value_counts().reindex(["A","B","C","D","E","F"], fill_value=0)
    clrs = [C.get(g,"#888") for g in gc.index]
    fig = go.Figure(go.Pie(
        labels=gc.index, values=gc.values, hole=0.6,
        marker=dict(colors=clrs, line=dict(color="#070710", width=3)),
        textinfo="label+value", textfont=dict(color="#FFFFFF", size=13),
        hovertemplate="%{label}: %{value} students (%{percent})<extra></extra>",
        pull=[0.04 if g == "F" else 0 for g in gc.index],
    ))
    fig.update_layout(**DL("Grade Distribution"))
    fig.add_annotation(text=f"<b>{len(df)}</b><br><span style='font-size:10px'>Students</span>",
                       x=0.5, y=0.5, showarrow=False,
                       font=dict(color="#FFFFFF", size=16, family="Space Grotesk"), align="center")
    return fig

def ch_pass_fail(df):
    counts = df["PassStatus"].value_counts()
    clrs = [C["green"] if s == "Pass" else C["red"] for s in counts.index]
    fig = go.Figure(go.Bar(
        x=counts.index, y=counts.values, marker=dict(color=clrs, line=dict(width=0), opacity=0.9),
        text=counts.values, textposition="outside",
        textfont=dict(color="#FFFFFF", size=15, family="Space Grotesk"),
    ))
    fig.update_layout(**DL("Pass vs Fail Students"), yaxis_range=[0, counts.max() * 1.3])
    return fig

def ch_att_marks(df):
    fig = px.scatter(df, x="Attendance", y="AvgMarks", color="Grade", color_discrete_map=C,
                     hover_data=["Name","Department"],
                     labels={"Attendance":"Attendance (%)","AvgMarks":"Average Marks"})
    fig.update_traces(marker=dict(size=10, line=dict(width=1, color="#070710"), opacity=0.85))
    fig.add_vline(x=75, line_dash="dash", line_color=C["amber"], line_width=1.5,
                  annotation_text="75% min", annotation_font=dict(color=C["amber"], size=11))
    fig.add_hline(y=50, line_dash="dash", line_color=C["red"], line_width=1.5,
                  annotation_text="50 baseline", annotation_font=dict(color=C["red"], size=11))
    fig.update_layout(**DL("Attendance vs Average Marks"))
    return fig

def ch_study_marks(df):
    fig = px.scatter(df, x="StudyHours", y="AvgMarks", color="Department",
                     color_discrete_sequence=PALETTE, hover_data=["Name","Grade"],
                     trendline="ols",
                     labels={"StudyHours":"Daily Study Hours","AvgMarks":"Average Marks"})
    fig.update_traces(marker=dict(size=10, line=dict(width=1, color="#070710"), opacity=0.85))
    fig.update_layout(**DL("Study Hours vs Average Marks"))
    return fig

def ch_heatmap(df):
    cols = SUBJECT_COLS + ["Attendance","StudyHours","AssignmentScore","AvgMarks"]
    corr = df[cols].corr().round(2)
    fig = go.Figure(go.Heatmap(
        z=corr.values, x=corr.columns.tolist(), y=corr.index.tolist(),
        colorscale=[[0,"#EF4444"],[0.35,"#1A0A2E"],[0.5,"#0A0A14"],[0.65,"#0D1535"],[1,"#A855F7"]],
        zmid=0, text=corr.values, texttemplate="%{text:.2f}",
        textfont=dict(color="#FFFFFF", size=11),
        hovertemplate="%{x} × %{y}: %{z}<extra></extra>",
    ))
    fig.update_layout(**DL("Correlation Heatmap", h=440))
    return fig

def ch_histogram(df):
    fig = go.Figure(go.Histogram(
        x=df["AvgMarks"], nbinsx=22,
        marker=dict(
            color=df["AvgMarks"].tolist(),
            colorscale=[[0,"#EF4444"],[0.4,"#F59E0B"],[0.7,"#3B82F6"],[1,"#22C55E"]],
            line=dict(width=0), opacity=0.9,
        ),
        hovertemplate="Marks: %{x}<br>Count: %{y}<extra></extra>",
    ))
    fig.update_layout(**DL("Distribution of Average Marks"),
                      xaxis_title="Average Marks", yaxis_title="Number of Students")
    return fig

def ch_top10(df):
    top = df.nlargest(10, "AvgMarks")[["Name","AvgMarks","Grade","Department"]].sort_values("AvgMarks")
    clrs = [C.get(g,"#888") for g in top["Grade"]]
    fig = go.Figure(go.Bar(
        y=top["Name"], x=top["AvgMarks"], orientation="h",
        marker=dict(color=clrs, line=dict(width=0), opacity=0.9),
        text=top["AvgMarks"], texttemplate="%{text:.1f}", textposition="outside",
        textfont=dict(color="#FFFFFF", size=12),
        customdata=top[["Grade","Department"]].values,
        hovertemplate="%{y}<br>Marks: %{x:.1f}<br>Grade: %{customdata[0]}<br>%{customdata[1]}<extra></extra>",
    ))
    fig.update_layout(**DL("Top 10 Students by Average Marks", h=420), xaxis_range=[0, 115])
    return fig

def ch_dept(df):
    da = df.groupby("Department")["AvgMarks"].mean().reset_index().sort_values("AvgMarks", ascending=False)
    fig = go.Figure()
    for i, row in da.iterrows():
        fig.add_trace(go.Bar(
            x=[row["Department"]], y=[row["AvgMarks"]],
            marker=dict(color=PALETTE[i % len(PALETTE)], opacity=0.9, line=dict(width=0)),
            text=[f"{row['AvgMarks']:.1f}"], textposition="outside",
            textfont=dict(color="#FFFFFF", size=12), showlegend=False,
        ))
    fig.update_layout(**DL("Department-wise Average Performance"), yaxis_range=[0, 115], barmode="group")
    return fig

def ch_box(df):
    fig = go.Figure()
    for i, s in enumerate(SUBJECT_COLS):
        c = PALETTE[i % len(PALETTE)]
        fig.add_trace(go.Box(
            y=df[s], name=s, boxmean="sd",
            marker=dict(color=c, size=5),
            line=dict(color=c, width=1.5),
            fillcolor=f"rgba({int(c[1:3],16)},{int(c[3:5],16)},{int(c[5:7],16)},0.15)",
        ))
    fig.update_layout(**DL("Subject Marks Distribution (Box Plot)"))
    return fig

def ch_radar(df, row):
    cats = SUBJECT_COLS + ["Attendance","AssignmentScore"]
    v_s = [row[c] for c in cats]; v_c = [df[c].mean() for c in cats]
    gc = C.get(row["Grade"], C["purple"])
    r2, g2, b2 = int(gc[1:3],16), int(gc[3:5],16), int(gc[5:7],16)
    fig = go.Figure()
    fig.add_trace(go.Scatterpolar(r=v_s, theta=cats, fill="toself", name=row["Name"],
                                  line=dict(color=gc, width=2.5),
                                  fillcolor=f"rgba({r2},{g2},{b2},0.15)"))
    fig.add_trace(go.Scatterpolar(r=v_c, theta=cats, fill="toself", name="Class Avg",
                                  line=dict(color=C["blue"], width=1.5, dash="dot"),
                                  fillcolor="rgba(59,130,246,0.06)"))
    fig.update_layout(
        polar=dict(bgcolor="#070710",
                   radialaxis=dict(visible=True, range=[0,100],
                                   tickfont=dict(color="#5A5A7A"),
                                   gridcolor="rgba(255,255,255,0.05)"),
                   angularaxis=dict(tickfont=dict(color="#CCCCEE", size=12))),
        **DL(f"{row['Name']} vs Class Average", h=380))
    return fig

def ch_trend_line(df, student_id):
    """Simulated semester trend for a student (uses class data for context)."""
    df2 = df.copy()
    sems = sorted(df2["Semester"].unique())
    trend = df2.groupby("Semester")["AvgMarks"].mean().reset_index()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=trend["Semester"], y=trend["AvgMarks"],
                             mode="lines+markers", name="Class Avg",
                             line=dict(color=C["blue"], width=2, dash="dot"),
                             marker=dict(size=7)))
    student_rows = df2[df2["StudentID"] == student_id]
    if not student_rows.empty:
        fig.add_trace(go.Scatter(x=student_rows["Semester"], y=student_rows["AvgMarks"],
                                 mode="markers", name="This Student",
                                 marker=dict(size=14, color=C["purple"], symbol="star")))
    fig.update_layout(**DL("Semester-wise Class Performance Trend"), xaxis_title="Semester")
    return fig

def ch_dept_sem_heatmap(df):
    pivot = df.pivot_table(values="AvgMarks", index="Department", columns="Semester", aggfunc="mean")
    fig = go.Figure(go.Heatmap(
        z=pivot.values, x=[f"Sem {s}" for s in pivot.columns], y=pivot.index.tolist(),
        colorscale=[[0,"#EF4444"],[0.5,"#F59E0B"],[1,"#22C55E"]],
        text=np.round(pivot.values, 1), texttemplate="%{text}",
        textfont=dict(color="#FFFFFF", size=12),
        hovertemplate="Dept: %{y}<br>%{x}: %{z:.1f}<extra></extra>",
    ))
    fig.update_layout(**DL("Department × Semester Average Marks", h=420))
    return fig

def ch_attendance_donut(df):
    bands = [(">= 90%", (df["Attendance"] >= 90).sum()),
             ("75–90%", ((df["Attendance"] >= 75) & (df["Attendance"] < 90)).sum()),
             ("60–75%", ((df["Attendance"] >= 60) & (df["Attendance"] < 75)).sum()),
             ("< 60%",  (df["Attendance"] < 60).sum())]
    labels = [b[0] for b in bands]; vals = [b[1] for b in bands]
    colors = [C["green"], C["blue"], C["amber"], C["red"]]
    fig = go.Figure(go.Pie(labels=labels, values=vals, hole=0.55,
                           marker=dict(colors=colors, line=dict(color="#070710", width=3)),
                           textinfo="label+percent",
                           textfont=dict(color="#FFFFFF", size=12)))
    fig.update_layout(**DL("Attendance Distribution"))
    return fig


# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR & NAVIGATION
# ══════════════════════════════════════════════════════════════════════════════
NAV_PAGES = [
    ("🏠", "Dashboard"),
    ("👨‍🎓", "Student Records"),
    ("📊", "Performance Analytics"),
    ("📈", "Data Visualizations"),
    ("🚨", "Early Warning System"),
    ("🤖", "AI Prediction"),
    ("💬", "AI Academic Assistant"),
    ("🎯", "Smart Quiz"),
    ("🏆", "Goal Tracker"),
    ("🔬", "Digital Academic Twin"),
    ("🔮", "What-If Simulator"),
    ("📋", "Reports & Export"),
    ("🧬", "Data Generator"),
    ("⚙️", "Settings"),
]

def render_sidebar():
    with st.sidebar:
        st.markdown("""
        <div class="sb-logo">
            <div class="sb-logo-ring">🎓</div>
            <div class="sb-logo-name">AcademIQ</div>
            <div class="sb-logo-tag">● AI Student Intelligence Platform</div>
        </div>""", unsafe_allow_html=True)

        st.markdown('<div class="sb-section-lbl">Navigation</div>', unsafe_allow_html=True)
        nav_labels = [f"{icon}  {label}" for icon, label in NAV_PAGES]
        page = st.radio("__nav__", nav_labels, label_visibility="collapsed")

        st.markdown('<hr style="border:none;border-top:1px solid rgba(255,255,255,0.05);margin:16px 0;">', unsafe_allow_html=True)
        st.markdown('<div class="sb-section-lbl">Data Source</div>', unsafe_allow_html=True)
        src = st.radio("__src__", ["📄  Load Sample Data","📤  Upload CSV"], label_visibility="collapsed")

        if "Sample" in src:
            if st.button("Load Sample Data", use_container_width=True):
                if os.path.exists(SAMPLE_PATH):
                    raw = pd.read_csv(SAMPLE_PATH)
                    warns = load_data_into_state(raw, "Sample Dataset (55 students)")
                    st.success(f"Loaded {len(raw)} students!")
                    for w in warns: st.warning(w)
                else:
                    st.error("sample_students.csv not found.")
        else:
            up = st.file_uploader("Upload CSV", type=["csv","xlsx"], label_visibility="collapsed")
            if up:
                try:
                    raw = pd.read_csv(up) if up.name.endswith(".csv") else pd.read_excel(up)
                    warns = load_data_into_state(raw, f"Uploaded: {up.name}")
                    st.success(f"Loaded {len(raw)} rows!")
                    for w in warns: st.warning(w)
                except Exception as e:
                    st.error(f"Error: {e}")

        df = get_df()
        st.markdown('<hr style="border:none;border-top:1px solid rgba(255,255,255,0.05);margin:16px 0;">', unsafe_allow_html=True)
        st.markdown('<div class="sb-section-lbl">Filters</div>', unsafe_allow_html=True)

        depts, sems, name = [], [], ""
        if not df.empty:
            do = sorted(df["Department"].unique().tolist())
            depts = st.multiselect("Department", do, default=do)
            so = sorted(df["Semester"].unique().tolist())
            sems = st.multiselect("Semester", so, default=so)
            name = st.text_input("Search Student", placeholder="Type name…")
        else:
            st.markdown('<p style="font-size:12px;color:#3A3A5A;padding:6px 0;">Load data to unlock filters</p>', unsafe_allow_html=True)

        if st.session_state.data_source:
            st.markdown(f"""
            <div class="sb-source">
                <div style="font-size:9px;color:#4A4A6A;text-transform:uppercase;letter-spacing:1px;">Active Source</div>
                <div style="font-size:12.5px;color:#FFF;font-weight:600;margin-top:3px;">{st.session_state.data_source}</div>
                <div style="font-size:11px;color:#A855F7;margin-top:3px;">{len(df)} students loaded</div>
            </div>""", unsafe_allow_html=True)

    raw_page = page.split("  ", 1)[-1].strip() if "  " in page else page.strip()
    return raw_page, depts, sems, name


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════
def pg_dashboard(df):
    if df.empty:
        st.markdown("""
        <div class="hero-banner">
            <div class="hero-title">AcademIQ<br>Student Intelligence Platform</div>
            <div class="hero-sub">AI-powered analytics, early warnings, predictions, and personalised learning — all in one platform.</div>
            <div class="hero-pill"><div class="hero-dot"></div> Load data to unlock all features</div>
        </div>""", unsafe_allow_html=True)
        st.markdown("""<div class="box-info">
            <strong>Get started:</strong><br><br>
            &bull; Click <strong>Load Sample Data</strong> in the sidebar for instant demo with 55 students.<br>
            &bull; Use <strong>Upload CSV</strong> to load your own dataset.<br>
            &bull; Go to <strong>Student Records</strong> to add students manually.
        </div>""", unsafe_allow_html=True)
        _csv_format()
        return

    total    = len(df)
    avg_m    = df["AvgMarks"].mean()
    pass_pct = (df["PassStatus"] == "Pass").mean() * 100
    avg_att  = df["Attendance"].mean()
    support  = int(df["NeedsSupport"].sum())
    top_a    = int((df["Grade"] == "A").sum())

    st.markdown(f"""
    <div class="hero-banner">
        <div class="hero-title">AcademIQ Dashboard</div>
        <div class="hero-sub">AI-Powered Student Performance Analytics & Academic Intelligence Platform</div>
        <div class="hero-pill"><div class="hero-dot"></div> {total} Students Analysed &nbsp;·&nbsp; Pass Rate: {pass_pct:.1f}%</div>
    </div>""", unsafe_allow_html=True)

    sec("Key Performance Indicators", f"{total} Students")
    kpi_row([
        ("Total Students",  str(total),          "currently enrolled",             C["blue"],   "👥"),
        ("Average Marks",   f"{avg_m:.1f}",       "overall class average",          C["purple"], "⭐"),
        ("Pass Rate",       f"{pass_pct:.1f}%",   f"{int(pass_pct*total/100)} passing", C["green"], "✅"),
        ("Avg Attendance",  f"{avg_att:.1f}%",    "class attendance",               C["amber"],  "📅"),
        ("Need Support",    str(support),         "flagged for review",             C["red"],    "🚨"),
        ("Grade A",         str(top_a),           "top performers",                 C["pink"],   "🏆"),
    ])

    divider()
    sec("Performance Overview")
    c1, c2 = st.columns(2)
    with c1: st.plotly_chart(ch_subject_avg(df), use_container_width=True, theme=None)
    with c2: st.plotly_chart(ch_grade_dist(df),  use_container_width=True, theme=None)
    c3, c4 = st.columns(2)
    with c3: st.plotly_chart(ch_pass_fail(df),  use_container_width=True, theme=None)
    with c4: st.plotly_chart(ch_top10(df),      use_container_width=True, theme=None)

    divider()
    sec("Department & Semester Analysis")
    c5, c6 = st.columns(2)
    with c5: st.plotly_chart(ch_dept(df), use_container_width=True, theme=None)
    with c6:
        if df["Semester"].nunique() > 1 and df["Department"].nunique() > 1:
            st.plotly_chart(ch_dept_sem_heatmap(df), use_container_width=True, theme=None)
        else:
            st.plotly_chart(ch_att_marks(df), use_container_width=True, theme=None)

    divider()
    sec("Quick Insights")
    low_att = df[df["Attendance"] < 75]
    fail_s  = df[df["PassStatus"] == "Fail"]
    best    = df.loc[df["AvgMarks"].idxmax()]
    high_w  = df[df["WarnPriority"] == "High"]
    ca, cb, cc, cd = st.columns(4)
    with ca:
        st.markdown(f"""
        <div class="insight-card" style="background:rgba(245,158,11,0.07);border-color:rgba(245,158,11,0.25);">
            <span style="font-size:20px;">⚠️</span><br>
            <strong style="font-size:28px;color:#FCD34D;">{len(low_att)}</strong>
            <span style="color:#B3B3B3;"> students</span><br>
            <span style="color:#7A7A8A;font-size:12px;">attendance below 75%</span>
        </div>""", unsafe_allow_html=True)
    with cb:
        st.markdown(f"""
        <div class="insight-card" style="background:rgba(239,68,68,0.07);border-color:rgba(239,68,68,0.25);">
            <span style="font-size:20px;">❌</span><br>
            <strong style="font-size:28px;color:#F87171;">{len(fail_s)}</strong>
            <span style="color:#B3B3B3;"> students</span><br>
            <span style="color:#7A7A8A;font-size:12px;">failing one or more subjects</span>
        </div>""", unsafe_allow_html=True)
    with cc:
        st.markdown(f"""
        <div class="insight-card" style="background:rgba(239,68,68,0.1);border-color:rgba(239,68,68,0.3);">
            <span style="font-size:20px;">🔴</span><br>
            <strong style="font-size:28px;color:#F87171;">{len(high_w)}</strong>
            <span style="color:#B3B3B3;"> students</span><br>
            <span style="color:#7A7A8A;font-size:12px;">HIGH priority warnings</span>
        </div>""", unsafe_allow_html=True)
    with cd:
        st.markdown(f"""
        <div class="insight-card" style="background:rgba(34,197,94,0.07);border-color:rgba(34,197,94,0.25);">
            <span style="font-size:20px;">🏆</span><br>
            <strong style="font-size:14px;color:#4ADE80;">{best['Name']}</strong><br>
            <span style="color:#7A7A8A;font-size:12px;">top student — {best['AvgMarks']:.1f} avg marks</span>
        </div>""", unsafe_allow_html=True)

    divider()
    sec("4-Type Analytics Summary")
    t1, t2, t3, t4 = st.tabs(["📋 Descriptive", "🔍 Diagnostic", "🔮 Predictive", "💊 Prescriptive"])
    desc = ml_descriptive(df)
    diag = ml_diagnostic(df)

    with t1:
        st.markdown(f"""
        <div class="twin-section">
        <strong>What happened?</strong><br><br>
        • Class average marks: <strong>{desc['avg_marks']}</strong> (median: {desc['median_marks']}, std: {desc['std_marks']})<br>
        • Pass rate: <strong>{desc['pass_rate']}%</strong><br>
        • Average attendance: <strong>{desc['avg_attendance']}%</strong><br>
        • Average study hours: <strong>{desc['avg_study']} hrs/day</strong><br>
        • Best performing department: <strong>{desc['top_dept']}</strong><br>
        • Best subject: <strong>{desc['best_subject']}</strong> &nbsp;|&nbsp; Needs improvement: <strong>{desc['weakest_subject']}</strong>
        </div>""", unsafe_allow_html=True)

    with t2:
        r2_txt = f"R² = {diag['r2']}" if diag.get('r2') is not None else "Need 10+ students for regression"
        st.markdown(f"""
        <div class="twin-section">
        <strong>What factors explain it?</strong> ({r2_txt})<br><br>
        • Attendance ↔ Avg Marks correlation: <strong>{diag.get('corr_Attendance','N/A')}</strong><br>
        • Study Hours ↔ Avg Marks correlation: <strong>{diag.get('corr_StudyHours','N/A')}</strong><br>
        • Assignment ↔ Avg Marks correlation: <strong>{diag.get('corr_AssignmentScore','N/A')}</strong><br>
        • Subject self-correlations with overall avg: {', '.join(f'{s}: {v}' for s,v in diag.get('subject_corrs',{}).items())}
        </div>""", unsafe_allow_html=True)

    with t3:
        if SK_OK and len(df) >= 10:
            st.markdown(f"""
            <div class="twin-section">
            <strong>What might happen next?</strong><br><br>
            • ML model (Gradient Boosting) is available with {len(df)} training samples.<br>
            • Go to <strong>AI Prediction</strong> page and select any student for individual next-exam predictions.<br>
            • Risk segmentation: High={len(df[df['WarnPriority']=='High'])}, Medium={len(df[df['WarnPriority']=='Medium'])}, Low={len(df[df['WarnPriority']=='Low'])} students.
            </div>""", unsafe_allow_html=True)
        else:
            st.markdown(f"""
            <div class="twin-section">
            <strong>What might happen next?</strong><br><br>
            • {"scikit-learn not installed — run pip install scikit-learn" if not SK_OK else f"Need at least 10 students for ML predictions (have {len(df)})."}
            </div>""", unsafe_allow_html=True)

    with t4:
        st.markdown(f"""
        <div class="twin-section">
        <strong>What should be done?</strong><br><br>
        • {len(df[df['WarnPriority']=='High'])} high-risk students need <strong>immediate intervention</strong> — check Early Warning System.<br>
        • {len(df[df['Attendance']<75])} students have sub-75% attendance — targeted attendance tracking recommended.<br>
        • Weakest subject <strong>{desc['weakest_subject']}</strong> (avg {df[desc['weakest_subject']].mean():.1f}) — arrange revision sessions.<br>
        • Students with &lt;3 hrs study/day: {len(df[df['StudyHours']<3])} — recommend study skill workshops.
        </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: STUDENT RECORDS
# ══════════════════════════════════════════════════════════════════════════════
def pg_records(df_f):
    pghdr("Student Records", "Add, view, edit and delete student data")

    sec("Add New Student")
    with st.form("add_form", clear_on_submit=True):
        r1 = st.columns(4)
        sid  = r1[0].text_input("Student ID *",   placeholder="e.g. S056")
        name = r1[1].text_input("Full Name *",    placeholder="e.g. Ravi Kumar")
        dept = r1[2].selectbox("Department *",
                               ["Computer Science","Electronics","Mechanical","Civil","Information Technology","Other"])
        sem  = r1[3].number_input("Semester", 1, 10, 1)

        # Show curriculum subjects for selected dept/sem
        subj_names = get_subjects_for(dept, sem)
        st.markdown(f'<p style="font-size:12px;color:#5A5A7A;margin:10px 0 6px;">Subjects for {dept}, Semester {sem}: '
                    f'<strong style="color:#A855F7;">{" · ".join(subj_names)}</strong></p>', unsafe_allow_html=True)
        st.markdown('<p style="font-size:13px;color:#6A6A8A;margin:14px 0 8px;font-weight:600;">Subject Marks (0 – 100)</p>', unsafe_allow_html=True)
        mc = st.columns(5)
        marks = {}
        for i, (col_key, label) in enumerate(zip(SUBJECT_COLS, subj_names)):
            marks[col_key] = mc[i].number_input(label, 0, 100, 50)

        st.markdown('<p style="font-size:13px;color:#6A6A8A;margin:14px 0 8px;font-weight:600;">Additional Details</p>', unsafe_allow_html=True)
        bc = st.columns(3)
        att   = bc[0].number_input("Attendance (%)", 0.0, 100.0, 75.0, 0.5)
        study = bc[1].number_input("Study Hours / day", 0.0, 24.0, 4.0, 0.5)
        asgn  = bc[2].number_input("Assignment Score", 0, 100, 70)
        done  = st.form_submit_button("➕ Add Student", use_container_width=True)

    if done:
        if not sid.strip() or not name.strip():
            st.error("Student ID and Name are required.")
        else:
            dfa = get_df()
            if not dfa.empty and sid.strip() in dfa["StudentID"].values:
                st.error(f"Student ID '{sid.strip()}' already exists.")
            else:
                nr = {"StudentID": sid.strip(), "Name": name.strip(), "Department": dept,
                      "Semester": int(sem), "Attendance": att, "StudyHours": study, "AssignmentScore": asgn}
                nr.update(marks)
                nr_raw = pd.concat([st.session_state.df_raw, pd.DataFrame([nr])], ignore_index=True) \
                         if st.session_state.df_raw is not None else pd.DataFrame([nr])
                load_data_into_state(nr_raw, st.session_state.data_source or "Manual Entry")
                st.success(f"✅ Student '{name.strip()}' added successfully!")
                st.rerun()

    dfa = get_df()
    if dfa.empty:
        st.markdown('<div class="box-info">No data yet. Add a student above or load sample data from the sidebar.</div>', unsafe_allow_html=True)
        return

    divider()
    sec("All Students", f"{len(df_f)} records")
    show = ["StudentID","Name","Department","Semester"] + SUBJECT_COLS + ["Attendance","StudyHours","AssignmentScore","AvgMarks","Grade","PassStatus"]
    disp = df_f[show].copy(); disp["AvgMarks"] = disp["AvgMarks"].round(1)
    st.dataframe(disp, hide_index=True, use_container_width=True,
                 column_config={
                     "Attendance": st.column_config.ProgressColumn("Attendance %", min_value=0, max_value=100, format="%.1f%%"),
                     "AvgMarks":   st.column_config.NumberColumn("Avg Marks", format="%.1f"),
                 })

    c1, c2 = st.columns(2)
    c1.download_button("📥 Download CSV", df_f[show].to_csv(index=False).encode("utf-8"),
                       file_name=f"records_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                       mime="text/csv", use_container_width=True)
    if XL_OK:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            df_f[show].to_excel(writer, index=False, sheet_name="Students")
        c2.download_button("📥 Download Excel", buf.getvalue(),
                           file_name=f"records_{datetime.now().strftime('%Y%m%d')}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True)

    divider()
    sec("Individual Student Profile")
    sid_sel = st.selectbox("Select Student", ["-- Select --"] + dfa["StudentID"].tolist(),
                           format_func=lambda x: x if x == "-- Select --" else
                           f"{x} — {dfa[dfa['StudentID']==x]['Name'].values[0]}" if x in dfa["StudentID"].values else x)
    if sid_sel != "-- Select --":
        row = st.session_state.df[st.session_state.df["StudentID"] == sid_sel].iloc[0]
        subj_names = get_subjects_for(row["Department"], row["Semester"])

        c1, c2, c3, c4 = st.columns(4)
        gc = C.get(row["Grade"], C["purple"])
        c1.markdown(f'<div class="kpi-card" style="--kpi-color:{gc};"><div class="kpi-label">Grade</div>'
                    f'<div class="kpi-value">{row["Grade"]}</div><div class="kpi-sub">Overall performance</div></div>', unsafe_allow_html=True)
        c2.markdown(f'<div class="kpi-card" style="--kpi-color:{C["blue"]};"><div class="kpi-label">Avg Marks</div>'
                    f'<div class="kpi-value">{row["AvgMarks"]:.1f}</div><div class="kpi-sub">out of 100</div></div>', unsafe_allow_html=True)
        att_c = C["green"] if row["Attendance"] >= 75 else C["red"]
        c3.markdown(f'<div class="kpi-card" style="--kpi-color:{att_c};"><div class="kpi-label">Attendance</div>'
                    f'<div class="kpi-value">{row["Attendance"]:.1f}%</div><div class="kpi-sub">{"✓ Good" if row["Attendance"]>=75 else "⚠ Below 75%"}</div></div>', unsafe_allow_html=True)
        ps_c = C["green"] if row["PassStatus"] == "Pass" else C["red"]
        c4.markdown(f'<div class="kpi-card" style="--kpi-color:{ps_c};"><div class="kpi-label">Status</div>'
                    f'<div class="kpi-value">{row["PassStatus"]}</div><div class="kpi-sub">{len(row["FailedSubjects"])} failed subjects</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        col_a, col_b = st.columns([1, 1])
        with col_a:
            st.plotly_chart(ch_radar(dfa, row), use_container_width=True, theme=None)
        with col_b:
            sec("Subject Marks")
            for subj, label in zip(SUBJECT_COLS, subj_names):
                mark = row[subj]
                bar_c = "#22C55E" if mark >= 75 else "#F59E0B" if mark >= 50 else "#EF4444"
                st.markdown(f'<div style="display:flex;justify-content:space-between;margin:6px 0;font-size:13px;">'
                            f'<span>{label}</span><strong style="color:{bar_c};">{mark:.0f}</strong></div>', unsafe_allow_html=True)
                st.progress(int(mark) / 100)

            recs = get_recommendations(row)
            st.markdown('<div style="margin-top:16px;font-size:12px;color:#5A5A7A;font-weight:700;text-transform:uppercase;letter-spacing:.8px;">Recommendations</div>', unsafe_allow_html=True)
            for r in recs:
                st.markdown(f'<div class="rec-row"><div class="rec-dot"></div><span>{r}</span></div>', unsafe_allow_html=True)

    divider()
    sec("Edit / Delete Student")
    sid_edit = st.selectbox("Select Student to Edit/Delete", ["-- Select --"] + dfa["StudentID"].tolist(), key="edit_sel")
    if sid_edit != "-- Select --":
        row = st.session_state.df[st.session_state.df["StudentID"] == sid_edit].iloc[0]
        te, td = st.tabs(["✏️ Edit Record","🗑️ Delete Record"])
        with te:
            with st.form("edit_form"):
                ec = st.columns(4)
                en = ec[0].text_input("Name", value=str(row["Name"]))
                ed = ec[1].selectbox("Department", ["Computer Science","Electronics","Mechanical","Civil","Information Technology","Other"],
                                     index=["Computer Science","Electronics","Mechanical","Civil","Information Technology","Other"].index(row["Department"])
                                     if row["Department"] in ["Computer Science","Electronics","Mechanical","Civil","Information Technology"] else 5)
                es = ec[2].number_input("Semester", 1, 10, int(row["Semester"]))
                st.markdown('<p style="font-size:13px;color:#6A6A8A;margin:10px 0 6px;font-weight:600;">Subject Marks</p>', unsafe_allow_html=True)
                em = st.columns(5)
                emk = {s: em[i].number_input(s, 0, 100, int(row[s])) for i, s in enumerate(SUBJECT_COLS)}
                eb = st.columns(3)
                ea  = eb[0].number_input("Attendance %", 0.0, 100.0, float(row["Attendance"]))
                esh = eb[1].number_input("Study Hours", 0.0, 24.0, float(row["StudyHours"]))
                eag = eb[2].number_input("Assignment Score", 0, 100, int(row["AssignmentScore"]))
                if st.form_submit_button("💾 Save Changes", use_container_width=True):
                    idx = st.session_state.df_raw[st.session_state.df_raw["StudentID"] == sid_edit].index[0]
                    st.session_state.df_raw.at[idx, "Name"] = en
                    st.session_state.df_raw.at[idx, "Department"] = ed
                    st.session_state.df_raw.at[idx, "Semester"] = es
                    for s in SUBJECT_COLS:
                        st.session_state.df_raw.at[idx, s] = emk[s]
                    st.session_state.df_raw.at[idx, "Attendance"]     = ea
                    st.session_state.df_raw.at[idx, "StudyHours"]     = esh
                    st.session_state.df_raw.at[idx, "AssignmentScore"] = eag
                    load_data_into_state(st.session_state.df_raw, st.session_state.data_source)
                    st.success("✅ Record updated!"); st.rerun()
        with td:
            st.markdown(f'<div class="box-danger">Permanently delete <strong>{row["Name"]}</strong> (ID: {sid_edit})?</div>', unsafe_allow_html=True)
            if st.button("🗑️ Confirm Delete", type="primary"):
                nr2 = st.session_state.df_raw[st.session_state.df_raw["StudentID"] != sid_edit].reset_index(drop=True)
                load_data_into_state(nr2, st.session_state.data_source)
                st.success(f"Deleted '{row['Name']}'."); st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: PERFORMANCE ANALYTICS
# ══════════════════════════════════════════════════════════════════════════════
def pg_analytics(df):
    pghdr("Performance Analytics", "Deep-dive subject, department and semester metrics")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    t1, t2, t3, t4 = st.tabs(["📚 Subjects", "🏛️ Department", "📅 Semester", "📊 Correlations"])

    with t1:
        sec("Subject-wise Statistics")
        ss = pd.DataFrame({
            "Subject": SUBJECT_COLS,
            "Average": [round(df[s].mean(), 2) for s in SUBJECT_COLS],
            "Highest": [int(df[s].max()) for s in SUBJECT_COLS],
            "Lowest":  [int(df[s].min()) for s in SUBJECT_COLS],
            "Std Dev": [round(df[s].std(), 2) for s in SUBJECT_COLS],
            "Pass Rate (%)": [round((df[s] >= PASS_MARK).mean() * 100, 1) for s in SUBJECT_COLS],
        })
        st.dataframe(ss, hide_index=True, use_container_width=True)
        c1, c2 = st.columns(2)
        with c1: st.plotly_chart(ch_subject_avg(df), use_container_width=True, theme=None)
        with c2: st.plotly_chart(ch_box(df),          use_container_width=True, theme=None)

    with t2:
        sec("Department-wise Breakdown")
        ds = df.groupby("Department").agg(
            Students  = ("StudentID","count"),
            AvgMarks  = ("AvgMarks","mean"),
            PassRate  = ("PassStatus", lambda x: round((x=="Pass").mean()*100,1)),
            AvgAtt    = ("Attendance","mean"),
            AvgAsgn   = ("AssignmentScore","mean"),
        ).round(2).reset_index()
        st.dataframe(ds, hide_index=True, use_container_width=True)
        st.plotly_chart(ch_dept(df), use_container_width=True, theme=None)

    with t3:
        sec("Semester-wise Performance")
        sw = df.groupby("Semester").agg(
            Students = ("StudentID","count"),
            AvgMarks = ("AvgMarks","mean"),
            PassRate = ("PassStatus", lambda x: round((x=="Pass").mean()*100,1)),
            AvgAtt   = ("Attendance","mean"),
        ).round(2).reset_index()
        st.dataframe(sw, hide_index=True, use_container_width=True)

        if df["Department"].nunique() > 1 and df["Semester"].nunique() > 1:
            st.plotly_chart(ch_dept_sem_heatmap(df), use_container_width=True, theme=None)
        else:
            st.plotly_chart(ch_att_marks(df), use_container_width=True, theme=None)

        sec("Study Hours Analysis")
        c1, c2 = st.columns(2)
        with c1: st.plotly_chart(ch_study_marks(df), use_container_width=True, theme=None)
        with c2:
            sh = df.groupby(df["StudyHours"].round(0).astype(int))["AvgMarks"].mean().reset_index()
            sh.columns = ["StudyHours","AvgMarks"]
            fig2 = go.Figure(go.Scatter(
                x=sh["StudyHours"], y=sh["AvgMarks"], mode="lines+markers",
                line=dict(color=C["purple"], width=2.5, shape="spline"),
                marker=dict(size=9, color=C["purple"]),
                fill="tozeroy", fillcolor="rgba(168,85,247,0.08)",
            ))
            fig2.update_layout(**DL("Avg Marks by Study Hours"),
                               xaxis_title="Daily Study Hours", yaxis_title="Average Marks")
            st.plotly_chart(fig2, use_container_width=True, theme=None)

    with t4:
        sec("Correlation Analysis")
        st.plotly_chart(ch_heatmap(df), use_container_width=True, theme=None)
        diag = ml_diagnostic(df)
        c1, c2, c3 = st.columns(3)
        for col, feat, label in [(c1,"Attendance","Attendance"),(c2,"StudyHours","Study Hours"),(c3,"AssignmentScore","Assignment")]:
            corr_val = diag.get(f"corr_{feat}", 0)
            corr_c = C["green"] if corr_val > 0.4 else C["amber"] if corr_val > 0.2 else C["gray"]
            col.markdown(f'<div class="kpi-card" style="--kpi-color:{corr_c};">'
                         f'<div class="kpi-label">{label} ↔ Marks</div>'
                         f'<div class="kpi-value">{corr_val}</div>'
                         f'<div class="kpi-sub">Pearson correlation</div></div>', unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# PAGE: DATA VISUALIZATIONS
# ══════════════════════════════════════════════════════════════════════════════
def pg_visualizations(df):
    pghdr("Data Visualizations", "Interactive charts connected to live student data")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    opts = ["All Charts","Subject Avg Marks","Grade Distribution","Pass vs Fail",
            "Attendance vs Marks","Study Hours vs Marks","Correlation Heatmap",
            "Marks Histogram","Top 10 Students","Subject Box Plot",
            "Attendance Donut","Department Heatmap"]
    choice = st.selectbox("Select Chart", opts)

    chart_map = {
        "Subject Avg Marks":    lambda: st.plotly_chart(ch_subject_avg(df),         use_container_width=True, theme=None),
        "Grade Distribution":   lambda: st.plotly_chart(ch_grade_dist(df),          use_container_width=True, theme=None),
        "Pass vs Fail":         lambda: st.plotly_chart(ch_pass_fail(df),           use_container_width=True, theme=None),
        "Attendance vs Marks":  lambda: st.plotly_chart(ch_att_marks(df),           use_container_width=True, theme=None),
        "Study Hours vs Marks": lambda: st.plotly_chart(ch_study_marks(df),         use_container_width=True, theme=None),
        "Correlation Heatmap":  lambda: st.plotly_chart(ch_heatmap(df),             use_container_width=True, theme=None),
        "Marks Histogram":      lambda: st.plotly_chart(ch_histogram(df),           use_container_width=True, theme=None),
        "Top 10 Students":      lambda: st.plotly_chart(ch_top10(df),               use_container_width=True, theme=None),
        "Subject Box Plot":     lambda: st.plotly_chart(ch_box(df),                 use_container_width=True, theme=None),
        "Attendance Donut":     lambda: st.plotly_chart(ch_attendance_donut(df),    use_container_width=True, theme=None),
        "Department Heatmap":   lambda: st.plotly_chart(ch_dept_sem_heatmap(df),    use_container_width=True, theme=None),
    }

    if choice == "All Charts":
        c1, c2 = st.columns(2)
        left  = ["Subject Avg Marks","Pass vs Fail","Study Hours vs Marks","Marks Histogram","Attendance Donut"]
        right = ["Grade Distribution","Attendance vs Marks","Top 10 Students","Subject Box Plot","Department Heatmap"]
        with c1:
            for k in left: chart_map[k]()
        with c2:
            for k in right: chart_map[k]()
        st.plotly_chart(ch_heatmap(df), use_container_width=True, theme=None)
    elif choice in chart_map:
        chart_map[choice]()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: EARLY WARNING SYSTEM
# ══════════════════════════════════════════════════════════════════════════════
def pg_early_warning(df):
    pghdr("Early Warning System", "Identify at-risk students before examinations")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    st.markdown('<div class="box-warn"><strong>Note:</strong> These flags are suggestions for faculty review — not definitive judgments about a student\'s ability.</div>', unsafe_allow_html=True)

    with st.expander("⚙️ Configure Alert Thresholds"):
        c1, c2, c3 = st.columns(3)
        at  = c1.slider("Min Attendance (%)", 50, 90, 75)
        mt  = c2.slider("Min Average Marks",   30, 70, 50)
        agt = c3.slider("Min Assignment Score", 20, 70, 40)

    sup = df[(df["FailedSubjects"].apply(len) > 0) | (df["Attendance"] < at) |
             (df["AvgMarks"] < mt) | (df["AssignmentScore"] < agt)].copy()

    sec("Warning Overview", f"{len(sup)} students flagged")
    high_c = len(sup[sup["WarnPriority"] == "High"])
    med_c  = len(sup[sup["WarnPriority"] == "Medium"])
    low_c  = len(sup[sup["WarnPriority"] == "Low"])
    kpi_row([
        ("Total Flagged",          str(len(sup)),                 "students need review",  C["amber"],  "🚨"),
        ("🔴 High Priority",       str(high_c),                  "immediate intervention",C["red"],    "🔴"),
        ("🟡 Medium Priority",     str(med_c),                   "monitor closely",       C["amber"],  "🟡"),
        ("🔵 Low Priority",        str(low_c),                   "preventive care",       C["blue"],   "🔵"),
        (f"Failing Subjects",      str(int((sup["FailedSubjects"].apply(len)>0).sum())), "students", C["red"], "❌"),
        (f"Low Attendance",        str(int((sup["Attendance"]<at).sum())),               "students", C["amber"], "📅"),
    ])

    if sup.empty:
        st.markdown('<div class="box-success">✅ No students flagged under current criteria.</div>', unsafe_allow_html=True)
        return

    divider()
    priority_filter = st.selectbox("Filter by Priority", ["All","High","Medium","Low"])
    if priority_filter != "All":
        sup = sup[sup["WarnPriority"] == priority_filter]

    sec("Student Warning Cards", f"{len(sup)} shown")
    for _, row in sup.iterrows():
        priority = row["WarnPriority"]
        badge_html = (f'<span class="warn-badge-high">🔴 HIGH PRIORITY</span>' if priority == "High"
                      else f'<span class="warn-badge-med">🟡 MEDIUM PRIORITY</span>' if priority == "Medium"
                      else f'<span class="warn-badge-low">🔵 LOW PRIORITY</span>')
        gc  = C.get(row["Grade"], C["purple"])
        sc  = C["green"] if row["PassStatus"] == "Pass" else C["red"]
        ac  = C["green"] if row["Attendance"] >= 75 else C["red"]
        mc_ = C["green"] if row["AvgMarks"] >= 50 else C["red"]
        fail_badges = "".join([f'<span class="b-fail">{s}</span> ' for s in row["FailedSubjects"]]) or '<span class="b-pass">All Passed</span>'
        recs = get_recommendations(row)
        recs_html = "".join([f'<div class="rec-row"><div class="rec-dot"></div><span>{r}</span></div>' for r in recs])
        status_badge = f'<span class="b-pass">{row["PassStatus"]}</span>' if row["PassStatus"] == "Pass" else f'<span class="b-fail">{row["PassStatus"]}</span>'

        # Warning reasons
        warn_reasons = []
        if len(row["FailedSubjects"]) > 0:   warn_reasons.append(f"Failed {len(row['FailedSubjects'])} subject(s)")
        if row["Attendance"] < at:            warn_reasons.append(f"Attendance {row['Attendance']:.1f}% < {at}%")
        if row["AvgMarks"] < mt:              warn_reasons.append(f"Avg marks {row['AvgMarks']:.1f} < {mt}")
        if row["AssignmentScore"] < agt:      warn_reasons.append(f"Assignment {row['AssignmentScore']} < {agt}")

        st.markdown(f"""
        <div class="sup-card">
          <div style="display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:12px;margin-bottom:8px;">
            <div>
              <div class="sup-name">{row['Name']}</div>
              <div class="sup-meta">ID: {row['StudentID']} · {row['Department']} · Semester {row['Semester']}</div>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
              {badge_html} <span class="b-grade">Grade {row['Grade']}</span> {status_badge}
            </div>
          </div>
          <div class="sup-stats">
            <div class="sup-stat"><div class="sup-stat-val" style="color:{mc_};">{row['AvgMarks']:.1f}</div><div class="sup-stat-lbl">Avg Marks</div></div>
            <div class="sup-stat"><div class="sup-stat-val" style="color:{ac};">{row['Attendance']:.1f}%</div><div class="sup-stat-lbl">Attendance</div></div>
            <div class="sup-stat"><div class="sup-stat-val" style="color:{C['blue']};">{row['AssignmentScore']}</div><div class="sup-stat-lbl">Assignment</div></div>
            <div class="sup-stat"><div class="sup-stat-val" style="color:{C['indigo']};">{row['StudyHours']}h</div><div class="sup-stat-lbl">Study/Day</div></div>
          </div>
          <div style="margin-bottom:10px;font-size:12.5px;">
            <span style="color:#F59E0B;font-weight:700;">⚠ Alert Reasons:</span>&nbsp;
            {" · ".join(warn_reasons)}<br>
            <span style="color:#F59E0B;font-weight:700;">Failed Subjects:</span>&nbsp;{fail_badges}
          </div>
          <div style="font-size:11px;color:#5A5A7A;font-weight:700;text-transform:uppercase;letter-spacing:.8px;margin-bottom:6px;">Recommendations</div>
          {recs_html}
        </div>""", unsafe_allow_html=True)

    divider()
    dl = sup[["StudentID","Name","Department","Semester","AvgMarks","Attendance",
              "AssignmentScore","PassStatus","WarnPriority","SupportReasons"]].copy()
    dl["AvgMarks"] = dl["AvgMarks"].round(1)
    dl["FailedSubjects"] = sup["FailedSubjects"].apply(lambda x: ", ".join(x) if x else "None")
    st.download_button("📥 Download Warning List (CSV)", dl.to_csv(index=False).encode("utf-8"),
                       file_name="warning_list.csv", mime="text/csv", use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: AI PREDICTION
# ══════════════════════════════════════════════════════════════════════════════
def pg_prediction(df):
    pghdr("AI Performance Prediction", "ML-powered next-exam score prediction and risk assessment")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    if not SK_OK:
        st.markdown('<div class="box-warn">⚠️ scikit-learn is not installed. Run <code>pip install scikit-learn</code> and restart.</div>', unsafe_allow_html=True)

    sec("Select Student for Prediction")
    st.markdown("""
    <style>
    /* AI Prediction selectbox — dark bg, white text, fully visible */
    div[data-testid="stSelectbox"] [data-baseweb="select"] > div:first-child {
        background-color: #1A1A2E !important;
        border: 1px solid #A855F7 !important;
        border-radius: 12px !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="select"] [class*="singleValue"],
    div[data-testid="stSelectbox"] [data-baseweb="select"] [class*="placeholder"],
    div[data-testid="stSelectbox"] [data-baseweb="select"] input,
    div[data-testid="stSelectbox"] [data-baseweb="select"] [data-baseweb="input-container"] * {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        background-color: transparent !important;
    }
    /* Dropdown list */
    div[data-testid="stSelectbox"] [data-baseweb="popover"],
    div[data-testid="stSelectbox"] [data-baseweb="menu"] {
        background-color: #1A1A2E !important;
        border: 1px solid #A855F7 !important;
        border-radius: 12px !important;
        box-shadow: 0 8px 32px rgba(0,0,0,0.6) !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="option"] {
        background-color: #1A1A2E !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        padding: 10px 16px !important;
        font-size: 13px !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="option"] * {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        background-color: transparent !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="option"]:hover,
    div[data-testid="stSelectbox"] [data-baseweb="option"][aria-selected="true"] {
        background-color: rgba(168,85,247,0.25) !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="option"]:hover *,
    div[data-testid="stSelectbox"] [data-baseweb="option"][aria-selected="true"] * {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
    }
    </style>
    """, unsafe_allow_html=True)
    sid_sel = st.selectbox("Student", ["-- Select --"] + df["StudentID"].tolist(),
                           format_func=lambda x: x if x == "-- Select --" else
                           f"{x} — {df[df['StudentID']==x]['Name'].values[0]}")
    if sid_sel == "-- Select --":
        st.markdown('<div class="box-info">Select a student above to generate AI predictions.</div>', unsafe_allow_html=True)
        return

    student = df[df["StudentID"] == sid_sel].iloc[0]
    result  = ml_predict_performance(df, student)

    sec(f"Prediction Report — {student['Name']}")
    if not result["available"]:
        st.markdown(f'<div class="box-warn">⚠️ {result["reason"]}</div>', unsafe_allow_html=True)
        # Still show current stats
        kpi_row([
            ("Current Avg",   f"{student['AvgMarks']:.1f}", "current marks",  C["blue"],  "📊"),
            ("Attendance",    f"{student['Attendance']:.1f}%", "attendance",   C["amber"], "📅"),
            ("Assignment",    f"{student['AssignmentScore']}", "score",        C["purple"],"📝"),
            ("Study Hours",   f"{student['StudyHours']}h",    "per day",      C["green"], "📚"),
        ])
        return

    risk_color = C["red"] if result["risk_level"]=="High" else C["amber"] if result["risk_level"]=="Medium" else C["green"]
    imp_color  = C["green"] if result["improvement"] >= 0 else C["red"]

    kpi_row([
        ("Current Avg",    f"{result['current_avg']}",        "marks now",             C["blue"],    "📊"),
        ("Predicted Avg",  f"{result['avg_predicted']}",      "next exam estimate",    C["purple"],  "🔮"),
        ("Confidence",     f"{result['confidence']:.0f}%",    "model confidence",      C["teal"],    "🎯"),
        ("Expected Δ",     f"{result['improvement']:+.1f}",   "predicted change",      imp_color,    "📈"),
        ("Failure Risk",   result["risk_level"],               f"score: {result['risk_score']}", risk_color, "⚠️"),
    ])

    divider()
    c1, c2 = st.columns(2)
    with c1:
        sec("Subject-wise Predicted Scores")
        subj_names = get_subjects_for(student["Department"], student["Semester"])
        for subj, label in zip(SUBJECT_COLS, subj_names):
            cur  = student[subj]
            pred = result["predictions"].get(subj, cur)
            delta = pred - cur
            d_col = "#22C55E" if delta >= 0 else "#EF4444"
            d_arrow = "▲" if delta >= 0 else "▼"
            bar_c = "#22C55E" if pred >= 75 else "#F59E0B" if pred >= 50 else "#EF4444"
            st.markdown(f"""
            <div style="display:flex;justify-content:space-between;align-items:center;margin:8px 0;font-size:13px;">
              <span style="width:160px;">{label}</span>
              <span style="color:#888;">Now: <strong style="color:#FFF;">{cur:.0f}</strong></span>
              <span style="margin:0 8px;">→</span>
              <span>Pred: <strong style="color:{bar_c};">{pred:.1f}</strong></span>
              <span style="color:{d_col};font-weight:700;font-size:12px;">{d_arrow}{abs(delta):.1f}</span>
            </div>""", unsafe_allow_html=True)
            st.progress(int(pred) / 100)

    with c2:
        sec("Feature Importance")
        if result["factors"]:
            factors = result["factors"]
            fig = go.Figure(go.Bar(
                x=[v for _, v in factors],
                y=[f.replace("_"," ") for f, _ in factors],
                orientation="h",
                marker=dict(color=PALETTE[:len(factors)], opacity=0.9),
                text=[f"{v:.3f}" for _, v in factors], textposition="outside",
                textfont=dict(color="#FFF", size=11),
            ))
            fig.update_layout(**DL("Top Prediction Factors", h=320),
                              xaxis_title="Importance Score")
            st.plotly_chart(fig, use_container_width=True, theme=None)

        sec("Risk Breakdown")
        risk_items = [
            ("Attendance",    student["Attendance"],       75,  "% (min 75%)"),
            ("Avg Marks",     student["AvgMarks"],         50,  " (target 50+)"),
            ("Assignment",    student["AssignmentScore"],  40,  " (target 40+)"),
            ("Study Hours",   student["StudyHours"],       3,   "h/day (target 3+)"),
        ]
        for label, val, threshold, unit in risk_items:
            ok = val >= threshold
            icon = "✅" if ok else "⚠️"
            col_v = C["green"] if ok else C["red"]
            st.markdown(f'<div style="display:flex;justify-content:space-between;padding:7px 0;'
                        f'border-bottom:1px solid rgba(255,255,255,0.04);font-size:13px;">'
                        f'<span>{icon} {label}</span>'
                        f'<strong style="color:{col_v};">{val:.1f}{unit}</strong></div>', unsafe_allow_html=True)

    divider()
    sec("AI Explanation")
    weak_subjs = [s for s in SUBJECT_COLS if student[s] < 50]
    strong_subjs = [s for s in SUBJECT_COLS if student[s] >= 75]
    explanation = f"""
    <div class="twin-section">
    <strong>How this prediction was generated:</strong><br><br>
    The model was trained using <strong>{len(df)} students</strong> as training data, using a
    Gradient Boosting Regressor. Features include attendance, study hours, assignment scores,
    and current subject marks. Cross-validation MAE was used to estimate confidence ({result['confidence']:.0f}%).<br><br>
    <strong>Key observations for {student['Name']}:</strong><br>
    • {'Strong subjects: ' + ', '.join(strong_subjs) if strong_subjs else 'No subjects scoring 75+'}<br>
    • {'Weak subjects: ' + ', '.join(weak_subjs) if weak_subjs else 'No subjects below 50'}<br>
    • Attendance at {student['Attendance']:.1f}% — {"within acceptable range" if student['Attendance']>=75 else "BELOW the 75% minimum"}<br>
    • Predicted {'improvement' if result['improvement']>=0 else 'decline'} of {abs(result['improvement']):.1f} marks from current average<br>
    • Overall failure risk: <strong>{result['risk_level']}</strong> (risk score: {result['risk_score']}/100)<br><br>
    <span style="color:#5A5A7A;font-size:12px;">⚠️ Predictions are estimates based on available data and should be reviewed by faculty before action.</span>
    </div>"""
    st.markdown(explanation, unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# AI CHATBOT ENGINE
# ══════════════════════════════════════════════════════════════════════════════
def ai_respond(query: str, df: pd.DataFrame, student_row=None) -> str:
    """Generate a data-grounded response to student/faculty queries."""
    q = query.lower().strip()

    # ── Helper: format subject list with marks
    def subj_summary(row):
        return ", ".join(f"{s}: {row[s]:.0f}" for s in SUBJECT_COLS)

    def class_context():
        if df.empty: return "No class data loaded."
        return (f"Class of {len(df)} students. Avg marks: {df['AvgMarks'].mean():.1f}. "
                f"Pass rate: {(df['PassStatus']=='Pass').mean()*100:.1f}%. "
                f"Avg attendance: {df['Attendance'].mean():.1f}%.")

    # ── Route by intent ──────────────────────────────────────────────────────
    # 1. Weak subject query
    if any(w in q for w in ["weak", "lowest", "fail", "poor subject", "bad subject", "struggling"]):
        if student_row is not None:
            worst = min(SUBJECT_COLS, key=lambda s: student_row[s])
            worst_m = student_row[worst]
            below = [s for s in SUBJECT_COLS if student_row[s] < 50]
            resp = f"📚 **Weak Subject Analysis for {student_row['Name']}**\n\n"
            resp += f"Your lowest scoring subject is **{worst}** with **{worst_m:.0f} marks**.\n\n"
            if below:
                resp += f"Subjects below 50 marks: **{', '.join(below)}**\n\n"
                resp += "**Recommended actions:**\n"
                resp += f"• Dedicate extra time to {below[0]} — start with foundational concepts\n"
                resp += "• Practice past exam papers for these subjects regularly\n"
                resp += "• Form study groups or seek teacher help for clarification\n"
                resp += "• Aim to raise each weak subject by at least 10 marks per week of focused study"
            else:
                resp += "Great news — all your subjects are above 50! Focus on pushing your weakest ones closer to 75+."
            return resp

        elif not df.empty:
            worst = min(SUBJECT_COLS, key=lambda s: df[s].mean())
            resp = f"📊 **Class-wide Weak Subject Analysis**\n\n"
            resp += f"The weakest subject across the class is **{worst}** (avg: {df[worst].mean():.1f}).\n\n"
            for s in SUBJECT_COLS:
                fail_rate = (df[s] < PASS_MARK).mean() * 100
                resp += f"• {s}: avg {df[s].mean():.1f}, fail rate {fail_rate:.1f}%\n"
            return resp

    # 2. How to improve
    elif any(w in q for w in ["improve", "better", "increase marks", "how to score", "tips", "suggestions"]):
        if student_row is not None:
            recs = get_recommendations(student_row)
            resp = f"🎯 **Personalised Improvement Plan for {student_row['Name']}**\n\n"
            resp += f"Current average: **{student_row['AvgMarks']:.1f}** | Attendance: **{student_row['Attendance']:.1f}%** | Study: **{student_row['StudyHours']}h/day**\n\n"
            resp += "**Your action plan:**\n"
            for i, r in enumerate(recs, 1):
                clean_r = re.sub(r'<[^>]+>', '', r)
                resp += f"{i}. {clean_r}\n"
            resp += "\n**General tips:**\n"
            resp += "• Study in focused 45-min blocks with 10-min breaks (Pomodoro technique)\n"
            resp += "• Review notes within 24 hours of a lecture to retain 80% more\n"
            resp += "• Solve at least 5 previous exam questions per subject per week"
            return resp
        return ("📚 **General Study Improvement Tips**\n\n"
                "1. Study 4–6 hours daily with regular breaks\n"
                "2. Maintain 85%+ attendance — most concepts build on classroom explanations\n"
                "3. Complete all assignments on time — they directly boost internal marks\n"
                "4. Identify weak topics early and address them before exams\n"
                "5. Form study groups for collaborative learning\n"
                "6. Use active recall (testing yourself) rather than passive re-reading")

    # 3. Current progress / status
    elif any(w in q for w in ["progress", "status", "how am i", "how am i doing", "my performance", "current"]):
        if student_row is not None:
            resp = f"📊 **Academic Progress Report — {student_row['Name']}**\n\n"
            resp += f"**Overall:** Grade **{student_row['Grade']}** | Average: **{student_row['AvgMarks']:.1f}/100** | Status: **{student_row['PassStatus']}**\n\n"
            resp += f"**Attendance:** {student_row['Attendance']:.1f}% — {'✅ Good' if student_row['Attendance']>=75 else '⚠️ Below minimum 75%'}\n"
            resp += f"**Study hours:** {student_row['StudyHours']}h/day — {'✅ Adequate' if student_row['StudyHours']>=4 else '⚠️ Increase to 4+ hours'}\n"
            resp += f"**Assignment:** {student_row['AssignmentScore']}/100 — {'✅ Good' if student_row['AssignmentScore']>=60 else '⚠️ Needs improvement'}\n\n"
            resp += "**Subject marks:**\n"
            for s in SUBJECT_COLS:
                m = student_row[s]
                icon = "✅" if m >= 75 else "⚠️" if m >= 50 else "❌"
                resp += f"{icon} {s}: {m:.0f}\n"
            if student_row["FailedSubjects"]:
                resp += f"\n⚠️ **Failed subjects:** {', '.join(student_row['FailedSubjects'])} — immediate attention needed!"
            return resp

        elif not df.empty:
            return class_context() + "\n\nSelect a specific student in the sidebar and ask again for personalised progress details."

    # 4. Next exam score target
    elif any(w in q for w in ["next exam", "how much", "need to score", "target", "required marks", "how many marks"]):
        if student_row is not None:
            curr = student_row["AvgMarks"]
            if curr < 35:
                needed = 35 - curr
                return (f"🎯 **Target Analysis for {student_row['Name']}**\n\n"
                        f"Current average: **{curr:.1f}**. You need to reach **35** to pass.\n"
                        f"Gap: **{needed:.1f} marks** — focus on your weakest subjects first.\n"
                        f"Recommended: aim for **50+** in each upcoming exam to build a safe buffer.")
            elif curr < 50:
                return (f"🎯 You're currently at **{curr:.1f}** (Grade {student_row['Grade']}).\n"
                        f"Aim for **60+** in your next exams to push into Grade C territory.\n"
                        f"Priority: raise {min(SUBJECT_COLS, key=lambda s: student_row[s])} above 50 first.")
            elif curr < 70:
                return (f"🎯 You're at **{curr:.1f}** (Grade {student_row['Grade']}).\n"
                        f"Target **80+** in next exams to reach Grade B.\n"
                        f"You're on track — maintain attendance and keep study hours above 5h/day.")
            else:
                return (f"🏆 Excellent! You're at **{curr:.1f}** (Grade {student_row['Grade']}).\n"
                        f"Aim to maintain **85+** to secure a Grade A.\n"
                        f"Focus on perfecting your weakest subject: {min(SUBJECT_COLS, key=lambda s: student_row[s])}.")
        return "Please select a specific student to calculate personalised exam targets."

    # 5. Study timetable
    elif any(w in q for w in ["timetable", "schedule", "study plan", "plan", "routine", "time table"]):
        base = student_row["StudyHours"] if student_row is not None else 4
        target = max(5, base + 1)
        name_str = f" for {student_row['Name']}" if student_row is not None else ""
        resp = f"📅 **Personalised Study Timetable{name_str}**\n\n"
        resp += f"Recommended daily study time: **{target} hours**\n\n"
        slots = [("6:00 – 7:30 AM", "Mathematics / Numerical subjects (fresh mind)"),
                 ("8:00 – 9:30 AM", "Physics / Technical theory"),
                 ("2:00 – 3:30 PM", "Chemistry / Memorisation-heavy topics"),
                 ("4:00 – 5:00 PM", "English / Communication skills"),
                 ("6:00 – 7:30 PM", "Computer Science / Coding practice"),
                 ("8:00 – 8:30 PM", "Review notes from today's lectures")]
        for time_slot, activity in slots[:target]:
            resp += f"• **{time_slot}** — {activity}\n"
        resp += "\n💡 Take a 10-min break every 45 minutes. Weekend: Revise the full week's content."
        if student_row is not None and student_row["FailedSubjects"]:
            resp += f"\n\n⚠️ Add extra 1h daily for: **{', '.join(student_row['FailedSubjects'])}**"
        return resp

    # 6. Class statistics
    elif any(w in q for w in ["class average", "class stats", "overall", "how is the class", "department", "topper"]):
        if df.empty: return "No class data loaded yet."
        top = df.loc[df["AvgMarks"].idxmax()]
        bottom = df.loc[df["AvgMarks"].idxmin()]
        return (f"📊 **Class Statistics**\n\n"
                f"• Total students: **{len(df)}**\n"
                f"• Class average: **{df['AvgMarks'].mean():.1f}**\n"
                f"• Pass rate: **{(df['PassStatus']=='Pass').mean()*100:.1f}%**\n"
                f"• Avg attendance: **{df['Attendance'].mean():.1f}%**\n"
                f"• Top student: **{top['Name']}** ({top['AvgMarks']:.1f} marks)\n"
                f"• Needs most support: **{bottom['Name']}** ({bottom['AvgMarks']:.1f} marks)\n"
                f"• Best department: **{df.groupby('Department')['AvgMarks'].mean().idxmax()}**\n"
                f"• Weakest subject: **{min(SUBJECT_COLS, key=lambda s: df[s].mean())}**")

    # 7. Attendance
    elif any(w in q for w in ["attendance", "absent", "present"]):
        if student_row is not None:
            att = student_row["Attendance"]
            if att >= 90:
                return f"✅ **{student_row['Name']}** has excellent attendance: **{att:.1f}%**. Keep it up!"
            elif att >= 75:
                return (f"📅 **{student_row['Name']}** attendance is **{att:.1f}%** — above the 75% minimum.\n"
                        f"Try to maintain above 85% for best results.")
            else:
                return (f"⚠️ **{student_row['Name']}** attendance is **{att:.1f}%** — BELOW the 75% minimum.\n"
                        f"Low attendance directly impacts exam eligibility and learning. Prioritise attending all classes immediately.")
        return f"Class average attendance is **{df['Attendance'].mean():.1f}%**. {len(df[df['Attendance']<75])} students are below the 75% threshold."

    # 8. Fallback
    else:
        topics = ["weak subjects", "how to improve", "current progress", "next exam target",
                  "study timetable", "class statistics", "attendance status"]
        return (f"🤖 I can help with: {', '.join(topics)}.\n\n"
                f"Try asking: *'What is my weakest subject?'* or *'Create a study plan for me'*.\n\n"
                f"{'Select a student above for personalised answers.' if student_row is None else ''}")


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: AI ACADEMIC ASSISTANT
# ══════════════════════════════════════════════════════════════════════════════
def pg_chatbot(df):
    pghdr("AI Academic Assistant", "Ask questions about your academic performance and get personalised guidance")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded. Load sample data to enable the AI Assistant.</div>', unsafe_allow_html=True)
        return

    col_chat, col_ctx = st.columns([3, 1])

    with col_ctx:
        sec("Context")
        student_names = ["🌐 Class Overview"] + [f"{r['StudentID']} — {r['Name']}" for _, r in df.iterrows()]
        sel = st.selectbox("Focus on", student_names, key="chat_ctx")
        student_row = None
        if sel != "🌐 Class Overview":
            sid = sel.split(" — ")[0]
            student_row = df[df["StudentID"] == sid].iloc[0] if sid in df["StudentID"].values else None

        if student_row is not None:
            st.markdown(f"""
            <div class="twin-section" style="margin-top:14px;">
            <div style="font-size:11px;color:#5A5A7A;margin-bottom:10px;text-transform:uppercase;letter-spacing:.8px;">Quick Stats</div>
            <strong>{student_row['Name']}</strong><br>
            Grade: <strong style="color:{C.get(student_row['Grade'],C['purple'])};">{student_row['Grade']}</strong>
            | Avg: <strong>{student_row['AvgMarks']:.1f}</strong><br>
            Att: {student_row['Attendance']:.1f}% | Study: {student_row['StudyHours']}h/day
            </div>""", unsafe_allow_html=True)

        st.markdown('<div style="font-size:11px;color:#5A5A7A;margin-top:16px;text-transform:uppercase;letter-spacing:.8px;">Quick Questions</div>', unsafe_allow_html=True)
        quick_qs = [
            "What is my weakest subject?",
            "How can I improve my marks?",
            "What is my current progress?",
            "How much should I score next exam?",
            "Create a study timetable for me",
            "What is the class average?",
        ]
        for qq in quick_qs:
            if st.button(qq, key=f"qq_{qq[:20]}", use_container_width=True):
                st.session_state.chat_history.append({"role":"user","content":qq})
                reply = ai_respond(qq, df, student_row)
                st.session_state.chat_history.append({"role":"ai","content":reply})
                st.rerun()

        if st.button("🗑️ Clear Chat", use_container_width=True):
            st.session_state.chat_history = []
            st.rerun()

    with col_chat:
        sec("Conversation")
        if not st.session_state.chat_history:
            st.markdown("""
            <div class="box-info">
            👋 Hello! I'm your AI Academic Assistant.<br><br>
            I can answer questions about:<br>
            • Your weak and strong subjects<br>
            • How to improve your marks<br>
            • Your current academic progress<br>
            • Target scores for upcoming exams<br>
            • Personalised study timetables<br><br>
            Select a student from the right panel, then ask me anything!
            </div>""", unsafe_allow_html=True)
        else:
            for msg in st.session_state.chat_history:
                if msg["role"] == "user":
                    st.markdown(f'<div class="chat-label-user">You</div>'
                                f'<div class="chat-bubble-user">{msg["content"]}</div>', unsafe_allow_html=True)
                else:
                    content_md = msg["content"].replace("\n", "<br>")
                    st.markdown(f'<div class="chat-label-ai">🤖 AcademIQ AI</div>'
                                f'<div class="chat-bubble-ai">{content_md}</div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        with st.form("chat_form", clear_on_submit=True):
            q_col, btn_col = st.columns([5, 1])
            user_q = q_col.text_input("Ask anything…", placeholder="e.g. How can I improve my Physics marks?",
                                       label_visibility="collapsed")
            submitted = btn_col.form_submit_button("Send")
        if submitted and user_q.strip():
            st.session_state.chat_history.append({"role":"user","content":user_q.strip()})
            reply = ai_respond(user_q.strip(), df, student_row)
            st.session_state.chat_history.append({"role":"ai","content":reply})
            st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: SMART QUIZ
# ══════════════════════════════════════════════════════════════════════════════
def pg_quiz(df):
    pghdr("Smart Quiz & Assessment", "Subject-wise quizzes with adaptive difficulty and performance tracking")

    # Init quiz state
    if "quiz_active" not in st.session_state:
        st.session_state.quiz_active = False
    if "quiz_q_idx" not in st.session_state:
        st.session_state.quiz_q_idx = 0
    if "quiz_answers" not in st.session_state:
        st.session_state.quiz_answers = {}
    if "quiz_subject" not in st.session_state:
        st.session_state.quiz_subject = None
    if "quiz_questions" not in st.session_state:
        st.session_state.quiz_questions = []
    if "quiz_score" not in st.session_state:
        st.session_state.quiz_score = None

    if not st.session_state.quiz_active:
        sec("Start a New Quiz")
        c1, c2, c3 = st.columns(3)
        subj   = c1.selectbox("Subject", list(QUIZ_BANK.keys()))
        n_qs   = c2.slider("Number of Questions", 3, 6, 5)
        diff   = c3.selectbox("Difficulty Mode", ["Standard","Adaptive"])

        st.markdown('<div class="box-info">Adaptive difficulty: harder questions appear if you answer correctly; easier if you miss.</div>', unsafe_allow_html=True)

        if st.button("🚀 Start Quiz", use_container_width=True):
            pool = QUIZ_BANK.get(subj, [])
            selected = pool[:n_qs] if len(pool) >= n_qs else pool
            st.session_state.quiz_active    = True
            st.session_state.quiz_subject   = subj
            st.session_state.quiz_questions = selected
            st.session_state.quiz_q_idx     = 0
            st.session_state.quiz_answers   = {}
            st.session_state.quiz_score     = None
            st.rerun()

        # Quiz history
        if st.session_state.quiz_history:
            divider()
            sec("Quiz History", f"{len(st.session_state.quiz_history)} attempts")
            hist_df = pd.DataFrame(st.session_state.quiz_history)
            st.dataframe(hist_df, hide_index=True, use_container_width=True)

            # Weakness map
            weakness = defaultdict(lambda: {"correct":0,"total":0})
            for attempt in st.session_state.quiz_history:
                s = attempt.get("Subject","")
                weakness[s]["total"]   += attempt.get("Questions",0)
                weakness[s]["correct"] += attempt.get("Score",0)
            sec("Subject Performance Summary")
            for subj_k, stats in weakness.items():
                pct = stats["correct"] / stats["total"] * 100 if stats["total"] > 0 else 0
                col_v = C["green"] if pct >= 70 else C["amber"] if pct >= 50 else C["red"]
                st.markdown(f'<div style="display:flex;justify-content:space-between;padding:7px 0;'
                            f'border-bottom:1px solid rgba(255,255,255,0.04);font-size:13px;">'
                            f'<span>{subj_k}</span>'
                            f'<strong style="color:{col_v};">{stats["correct"]}/{stats["total"]} ({pct:.0f}%)</strong></div>',
                            unsafe_allow_html=True)
        return

    # Active quiz
    questions = st.session_state.quiz_questions
    q_idx     = st.session_state.quiz_q_idx
    total_qs  = len(questions)

    if q_idx >= total_qs:
        # Show results
        score = sum(1 for i, q in enumerate(questions)
                    if st.session_state.quiz_answers.get(i) == q["ans"])
        pct = score / total_qs * 100

        st.markdown(f"""
        <div class="hero-banner" style="text-align:center;">
            <div class="hero-title" style="font-size:28px;">Quiz Complete! 🎉</div>
            <div style="font-size:48px;font-weight:800;color:{'#22C55E' if pct>=70 else '#F59E0B' if pct>=50 else '#EF4444'};">
                {score}/{total_qs}
            </div>
            <div class="hero-sub">{pct:.0f}% — {'Excellent!' if pct>=80 else 'Good job!' if pct>=60 else 'Keep practising!'}</div>
        </div>""", unsafe_allow_html=True)

        sec("Detailed Review")
        for i, q in enumerate(questions):
            user_ans = st.session_state.quiz_answers.get(i)
            correct  = q["ans"]
            is_right = (user_ans == correct)
            icon     = "✅" if is_right else "❌"
            border_c = "rgba(34,197,94,0.3)" if is_right else "rgba(239,68,68,0.3)"
            bg_c     = "rgba(34,197,94,0.06)" if is_right else "rgba(239,68,68,0.06)"
            user_txt = q["opts"][user_ans] if user_ans is not None else "Not answered"
            correct_txt = q["opts"][correct]

            st.markdown(f"""
            <div style="background:{bg_c};border:1px solid {border_c};border-radius:14px;padding:16px 20px;margin:10px 0;">
              <div style="font-size:14px;font-weight:600;margin-bottom:8px;">{icon} Q{i+1}. {q['q']}</div>
              <div style="font-size:13px;color:#9A9AB0;">Your answer: <strong style="color:{'#4ADE80' if is_right else '#F87171'};">{user_txt}</strong></div>
              {'<div style="font-size:13px;color:#9A9AB0;">Correct answer: <strong style="color:#4ADE80;">' + correct_txt + '</strong></div>' if not is_right else ''}
              <div style="font-size:12px;color:#6A6A8A;margin-top:8px;border-top:1px solid rgba(255,255,255,0.05);padding-top:8px;">💡 {q.get('exp','')}</div>
            </div>""", unsafe_allow_html=True)

        # Save to history
        st.session_state.quiz_history.append({
            "Date":     datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Subject":  st.session_state.quiz_subject,
            "Score":    score,
            "Questions": total_qs,
            "Percentage": f"{pct:.0f}%",
            "Result":   "Pass" if pct >= 50 else "Fail",
        })

        if st.button("🔄 Take Another Quiz", use_container_width=True):
            st.session_state.quiz_active  = False
            st.session_state.quiz_q_idx   = 0
            st.session_state.quiz_answers = {}
            st.rerun()
        return

    # Current question
    q = questions[q_idx]
    st.markdown(f"""
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:16px;">
        <div style="font-size:13px;color:#5A5A7A;">Question {q_idx+1} of {total_qs} · {st.session_state.quiz_subject}</div>
        <div style="font-size:13px;color:#A855F7;">Score so far: {sum(1 for i2,q2 in enumerate(questions[:q_idx]) if st.session_state.quiz_answers.get(i2)==q2['ans'])}</div>
    </div>""", unsafe_allow_html=True)

    st.progress((q_idx) / total_qs)
    st.markdown(f'<div style="font-size:16px;font-weight:600;padding:20px 0 14px;">{q["q"]}</div>', unsafe_allow_html=True)

    already_answered = q_idx in st.session_state.quiz_answers
    for opt_i, opt_text in enumerate(q["opts"]):
        btn_label = f"{'✅ ' if already_answered and opt_i==q['ans'] else '❌ ' if already_answered and opt_i==st.session_state.quiz_answers.get(q_idx) and opt_i!=q['ans'] else ''}{opt_text}"
        if not already_answered:
            if st.button(btn_label, key=f"opt_{q_idx}_{opt_i}", use_container_width=True):
                st.session_state.quiz_answers[q_idx] = opt_i
                st.rerun()
        else:
            st.markdown(f'<div class="quiz-opt {"quiz-correct" if opt_i==q["ans"] else "quiz-wrong" if opt_i==st.session_state.quiz_answers.get(q_idx) else ""}">{btn_label}</div>',
                        unsafe_allow_html=True)

    if already_answered:
        is_right = st.session_state.quiz_answers.get(q_idx) == q["ans"]
        result_color = "#22C55E" if is_right else "#EF4444"
        result_text  = "Correct! ✅" if is_right else f"Incorrect ❌ — Correct: {q['opts'][q['ans']]}"
        st.markdown(f'<div style="color:{result_color};font-weight:600;margin:10px 0;">{result_text}</div>', unsafe_allow_html=True)
        st.markdown(f'<div style="font-size:13px;color:#6A6A8A;padding:10px;background:rgba(168,85,247,0.07);border-radius:10px;">💡 {q.get("exp","")}</div>', unsafe_allow_html=True)
        st.markdown("<br>", unsafe_allow_html=True)
        col_a, col_b = st.columns(2)
        with col_a:
            if st.button("⬅️ Previous" if q_idx > 0 else "—", disabled=(q_idx == 0), use_container_width=True):
                st.session_state.quiz_q_idx -= 1; st.rerun()
        with col_b:
            lbl = "Next Question ➡️" if q_idx < total_qs - 1 else "See Results 🎯"
            if st.button(lbl, use_container_width=True):
                st.session_state.quiz_q_idx += 1; st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: GOAL TRACKER
# ══════════════════════════════════════════════════════════════════════════════
def pg_goals(df):
    pghdr("Smart Goal Tracker", "Set academic targets, track progress and generate improvement strategies")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    sec("Select Student")
    sid_sel = st.selectbox("Student", ["-- Select --"] + df["StudentID"].tolist(),
                           format_func=lambda x: x if x == "-- Select --" else
                           f"{x} — {df[df['StudentID']==x]['Name'].values[0]}")
    if sid_sel == "-- Select --":
        st.markdown('<div class="box-info">Select a student to set and track goals.</div>', unsafe_allow_html=True); return

    student = df[df["StudentID"] == sid_sel].iloc[0]
    goals   = st.session_state.goals.get(sid_sel, {})

    sec(f"Set Goals for {student['Name']}")
    with st.form("goal_form"):
        c1, c2, c3 = st.columns(3)
        g_avg = c1.number_input("Target Avg Marks", 0, 100, int(goals.get("avg", min(100, int(student["AvgMarks"]) + 10))))
        g_att = c2.number_input("Target Attendance (%)", 0, 100, int(goals.get("att", max(75, int(student["Attendance"])))))
        g_asgn = c3.number_input("Target Assignment Score", 0, 100, int(goals.get("asgn", max(60, int(student["AssignmentScore"])))))
        st.markdown('<p style="font-size:13px;color:#6A6A8A;margin:12px 0 6px;font-weight:600;">Per-Subject Targets</p>', unsafe_allow_html=True)
        sc = st.columns(5)
        g_subj = {}
        for i, s in enumerate(SUBJECT_COLS):
            g_subj[s] = sc[i].number_input(s, 0, 100, int(goals.get(f"subj_{s}", min(100, int(student[s]) + 10))))
        if st.form_submit_button("💾 Save Goals", use_container_width=True):
            new_goals = {"avg": g_avg, "att": g_att, "asgn": g_asgn}
            for s in SUBJECT_COLS:
                new_goals[f"subj_{s}"] = g_subj[s]
            st.session_state.goals[sid_sel] = new_goals
            goals = new_goals
            st.success("✅ Goals saved!")
            st.rerun()

    if not goals:
        st.markdown('<div class="box-info">Set your targets above and save to start tracking.</div>', unsafe_allow_html=True)
        return

    divider()
    sec("Goal Progress Tracker")

    # Overall goals
    kpi_data = [
        ("Avg Marks Goal",   f"{student['AvgMarks']:.1f} / {goals['avg']}",   f"Need {max(0,goals['avg']-student['AvgMarks']):.1f} more",  C["purple"], "🎯"),
        ("Attendance Goal",  f"{student['Attendance']:.1f} / {goals['att']}%",  f"Need {max(0,goals['att']-student['Attendance']):.1f}% more", C["amber"],  "📅"),
        ("Assignment Goal",  f"{student['AssignmentScore']} / {goals['asgn']}", f"Need {max(0,goals['asgn']-student['AssignmentScore'])} more",  C["blue"],   "📝"),
    ]
    kpi_row(kpi_data)

    divider()
    c1, c2 = st.columns(2)
    with c1:
        sec("Subject-wise Goal Progress")
        for s in SUBJECT_COLS:
            current = student[s]
            target  = goals.get(f"subj_{s}", current)
            gap     = target - current
            achieved = current >= target
            pct_to_goal = min(100, int(current / target * 100)) if target > 0 else 100
            bar_c = C["green"] if achieved else C["amber"] if gap <= 10 else C["red"]
            icon  = "✅" if achieved else "🎯"
            st.markdown(f"""
            <div class="goal-card">
              <div style="display:flex;justify-content:space-between;margin-bottom:8px;">
                <span style="font-weight:600;">{icon} {s}</span>
                <span style="color:{bar_c};font-weight:700;">{current:.0f} / {target}</span>
              </div>
              <div style="font-size:12px;color:#5A5A7A;">{'🏆 Target achieved!' if achieved else f'Need {gap:.0f} more marks'}</div>
            </div>""", unsafe_allow_html=True)
            st.progress(pct_to_goal / 100)

    with c2:
        sec("Improvement Strategy")
        strategies = []
        if student["AvgMarks"] < goals["avg"]:
            gap = goals["avg"] - student["AvgMarks"]
            strategies.append(f"📈 Raise average by **{gap:.1f} marks** — focus on bottom 2 subjects first")
        if student["Attendance"] < goals["att"]:
            gap = goals["att"] - student["Attendance"]
            strategies.append(f"📅 Improve attendance by **{gap:.1f}%** — attend all classes for next 4 weeks")
        if student["AssignmentScore"] < goals["asgn"]:
            gap = goals["asgn"] - student["AssignmentScore"]
            strategies.append(f"📝 Raise assignment score by **{gap}** — submit all pending work this week")
        for s in SUBJECT_COLS:
            tgt = goals.get(f"subj_{s}", 0)
            if student[s] < tgt:
                gap = tgt - student[s]
                strategies.append(f"📚 {s}: need **{gap:.0f}** more marks — daily 30-min focused revision")

        if not strategies:
            st.markdown('<div class="box-success">🎉 All goals achieved! Set new, higher targets to keep improving.</div>', unsafe_allow_html=True)
        else:
            for strat in strategies:
                st.markdown(f'<div class="rec-row"><div class="rec-dot"></div><span>{strat}</span></div>', unsafe_allow_html=True)

        sec("Goal Timeline Estimate")
        avg_gap = max(0, goals["avg"] - student["AvgMarks"])
        if avg_gap > 0:
            weeks = max(1, int(avg_gap / 2))  # Estimate ~2 marks improvement per week of focused study
            st.markdown(f"""
            <div class="twin-section">
            At the standard pace of ~2 marks improvement per week of focused study:<br><br>
            • Reaching your average marks goal ({goals['avg']}) will take approximately <strong>{weeks} weeks</strong>.<br>
            • Start by improving your weakest subject: <strong>{min(SUBJECT_COLS, key=lambda s: student[s])}</strong><br>
            • Track weekly progress and adjust your strategy if needed.
            </div>""", unsafe_allow_html=True)
        else:
            st.markdown('<div class="box-success">Average marks goal already achieved! 🎉</div>', unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: DIGITAL ACADEMIC TWIN
# ══════════════════════════════════════════════════════════════════════════════
def pg_twin(df):
    pghdr("Digital Academic Twin", "A live, dynamic academic profile that reflects your performance, strengths and goals")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    sec("Select Student")
    sid_sel = st.selectbox("Student", ["-- Select --"] + df["StudentID"].tolist(),
                           format_func=lambda x: x if x == "-- Select --" else
                           f"{x} — {df[df['StudentID']==x]['Name'].values[0]}")
    if sid_sel == "-- Select --":
        st.markdown('<div class="box-info">Select a student to view their Digital Academic Twin.</div>', unsafe_allow_html=True)
        return

    student = df[df["StudentID"] == sid_sel].iloc[0]
    subj_names = get_subjects_for(student["Department"], student["Semester"])
    goals = st.session_state.goals.get(sid_sel, {})

    # ── Header card
    grade_color = C.get(student["Grade"], C["purple"])
    ps_color    = C["green"] if student["PassStatus"] == "Pass" else C["red"]
    st.markdown(f"""
    <div class="hero-banner" style="padding:32px 40px;">
      <div style="display:flex;align-items:center;gap:24px;flex-wrap:wrap;">
        <div style="width:72px;height:72px;border-radius:20px;background:linear-gradient(135deg,{grade_color},{C['indigo']});
                    display:flex;align-items:center;justify-content:center;font-size:32px;
                    box-shadow:0 8px 28px rgba(168,85,247,0.4);">🎓</div>
        <div>
          <div class="hero-title" style="font-size:28px;margin-bottom:4px;">{student['Name']}</div>
          <div style="font-size:13px;color:#8A8AAA;">{student['StudentID']} · {student['Department']} · Semester {student['Semester']}</div>
          <div style="margin-top:8px;">
            <span class="b-grade">Grade {student['Grade']}</span>&nbsp;
            <span class="{'b-pass' if student['PassStatus']=='Pass' else 'b-fail'}">{student['PassStatus']}</span>&nbsp;
            <span class="b-blue">Avg: {student['AvgMarks']:.1f}</span>
          </div>
        </div>
      </div>
    </div>""", unsafe_allow_html=True)

    t1, t2, t3, t4, t5 = st.tabs(["📊 Overview","💪 Strengths & Gaps","📈 Performance Profile","🎯 Goals","🔮 AI Insights"])

    with t1:
        kpi_row([
            ("Average Marks",    f"{student['AvgMarks']:.1f}", "out of 100",          grade_color,    "⭐"),
            ("Attendance",       f"{student['Attendance']:.1f}%", "class attendance",  C["amber"],     "📅"),
            ("Assignment Score", f"{student['AssignmentScore']}", "out of 100",        C["blue"],      "📝"),
            ("Study Hours",      f"{student['StudyHours']}h",   "per day",             C["teal"],      "📚"),
            ("Pass Status",      student["PassStatus"],          f"{len(student['FailedSubjects'])} failed", ps_color, "✅"),
            ("Warning Priority", student["WarnPriority"],       "risk level",          C["red"] if student["WarnPriority"]=="High" else C["amber"] if student["WarnPriority"]=="Medium" else C["green"], "⚠️"),
        ])

        divider()
        sec("Subject Performance")
        for subj, label in zip(SUBJECT_COLS, subj_names):
            mark   = student[subj]
            cls_avg = df[subj].mean()
            diff    = mark - cls_avg
            bar_c   = "#22C55E" if mark >= 75 else "#F59E0B" if mark >= 50 else "#EF4444"
            diff_txt = f"+{diff:.1f}" if diff >= 0 else f"{diff:.1f}"
            diff_c  = "#22C55E" if diff >= 0 else "#EF4444"
            st.markdown(f"""
            <div style="display:grid;grid-template-columns:140px 1fr 60px 90px;gap:14px;align-items:center;
                        padding:8px 0;border-bottom:1px solid rgba(255,255,255,0.04);">
              <span style="font-size:13px;">{label}</span>
              <div style="background:rgba(255,255,255,0.05);border-radius:6px;height:8px;overflow:hidden;">
                <div style="width:{mark}%;height:8px;background:{bar_c};border-radius:6px;"></div>
              </div>
              <strong style="color:{bar_c};text-align:right;">{mark:.0f}</strong>
              <span style="color:{diff_c};font-size:12px;text-align:right;">{diff_txt} vs class</span>
            </div>""", unsafe_allow_html=True)

    with t2:
        strong  = [s for s in SUBJECT_COLS if student[s] >= 75]
        average = [s for s in SUBJECT_COLS if 50 <= student[s] < 75]
        weak    = [s for s in SUBJECT_COLS if student[s] < 50]

        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown('<div class="box-success"><strong>💪 Strong Subjects</strong><br>'
                        + ('<br>'.join(f'• {s} ({student[s]:.0f})' for s in strong) if strong else '• None yet')
                        + '</div>', unsafe_allow_html=True)
        with c2:
            st.markdown('<div class="box-warn"><strong>📊 Average Subjects</strong><br>'
                        + ('<br>'.join(f'• {s} ({student[s]:.0f})' for s in average) if average else '• None')
                        + '</div>', unsafe_allow_html=True)
        with c3:
            st.markdown('<div class="box-danger"><strong>⚠️ Weak Subjects</strong><br>'
                        + ('<br>'.join(f'• {s} ({student[s]:.0f})' for s in weak) if weak else '• None!')
                        + '</div>', unsafe_allow_html=True)

        sec("Skill Radar")
        st.plotly_chart(ch_radar(df, student), use_container_width=True, theme=None)

    with t3:
        sec("Class Comparison")
        comp_data = []
        for s in SUBJECT_COLS:
            comp_data.append({
                "Subject": s, "Student": student[s],
                "Class Avg": round(df[s].mean(), 1),
                "Class Best": df[s].max()
            })
        comp_df = pd.DataFrame(comp_data)

        fig = go.Figure()
        fig.add_trace(go.Bar(name="Student", x=comp_df["Subject"], y=comp_df["Student"],
                             marker_color=C["purple"], opacity=0.9))
        fig.add_trace(go.Bar(name="Class Avg", x=comp_df["Subject"], y=comp_df["Class Avg"],
                             marker_color=C["blue"], opacity=0.6))
        fig.add_trace(go.Bar(name="Class Best", x=comp_df["Subject"], y=comp_df["Class Best"],
                             marker_color=C["green"], opacity=0.4))
        fig.update_layout(**DL(f"{student['Name']} vs Class"), barmode="group", yaxis_range=[0,115])
        st.plotly_chart(fig, use_container_width=True, theme=None)

        sec("Department Rank")
        dept_df = df[df["Department"] == student["Department"]].copy()
        dept_df = dept_df.sort_values("AvgMarks", ascending=False).reset_index(drop=True)
        rank = dept_df[dept_df["StudentID"] == sid_sel].index[0] + 1 if sid_sel in dept_df["StudentID"].values else "N/A"
        st.markdown(f'<div class="twin-section">Rank in <strong>{student["Department"]}</strong>: '
                    f'<strong style="font-size:28px;color:{C["purple"]};">{rank}</strong> out of {len(dept_df)}</div>',
                    unsafe_allow_html=True)

    with t4:
        if goals:
            sec("Active Goals")
            goal_items = [
                ("Average Marks", student["AvgMarks"], goals.get("avg", 100)),
                ("Attendance",    student["Attendance"], goals.get("att", 100)),
                ("Assignment",    student["AssignmentScore"], goals.get("asgn", 100)),
            ]
            for label, current, target in goal_items:
                pct = min(100, int(current / target * 100)) if target > 0 else 100
                achieved = current >= target
                col_v = C["green"] if achieved else C["amber"]
                st.markdown(f'<div style="display:flex;justify-content:space-between;padding:6px 0;font-size:13px;">'
                            f'<span>{"✅" if achieved else "🎯"} {label}</span>'
                            f'<strong style="color:{col_v};">{current:.1f} / {target}</strong></div>',
                            unsafe_allow_html=True)
                st.progress(pct / 100)
        else:
            st.markdown('<div class="box-info">No goals set. Go to <strong>Goal Tracker</strong> to set targets.</div>', unsafe_allow_html=True)

    with t5:
        sec("AI Academic Insights")
        recs = get_recommendations(student)
        st.markdown('<div class="twin-section">', unsafe_allow_html=True)
        for r in recs:
            st.markdown(f'<div class="rec-row"><div class="rec-dot"></div><span>{r}</span></div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        if SK_OK and len(df) >= 10:
            sec("Predictive Outlook")
            pred_result = ml_predict_performance(df, student)
            if pred_result["available"]:
                imp_c = C["green"] if pred_result["improvement"] >= 0 else C["red"]
                st.markdown(f"""
                <div class="twin-section">
                <strong>Next Exam Prediction (ML Model):</strong><br><br>
                • Predicted average: <strong style="color:{C['purple']};">{pred_result['avg_predicted']}</strong>
                  (current: {pred_result['current_avg']})<br>
                • Expected change: <strong style="color:{imp_c};">{pred_result['improvement']:+.1f} marks</strong><br>
                • Failure risk: <strong>{pred_result['risk_level']}</strong><br>
                • Model confidence: {pred_result['confidence']:.0f}%<br><br>
                <span style="font-size:11px;color:#5A5A7A;">Based on {len(df)} students training data · Gradient Boosting model</span>
                </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: WHAT-IF SIMULATOR
# ══════════════════════════════════════════════════════════════════════════════
def pg_simulator(df):
    pghdr("What-If Performance Simulator", "Simulate academic scenarios and see how they affect your predicted performance")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    st.markdown('<div class="box-info">⚡ <strong>Simulation mode:</strong> Adjust sliders to see how changes would affect performance. '
                'Simulated values are <strong>clearly distinguished</strong> from actual data and do not modify records.</div>',
                unsafe_allow_html=True)

    sec("Select Student")
    sid_sel = st.selectbox("Student", ["-- Select --"] + df["StudentID"].tolist(),
                           format_func=lambda x: x if x == "-- Select --" else
                           f"{x} — {df[df['StudentID']==x]['Name'].values[0]}")
    if sid_sel == "-- Select --":
        st.markdown('<div class="box-info">Select a student to run simulations.</div>', unsafe_allow_html=True)
        return

    student = df[df["StudentID"] == sid_sel].iloc[0]
    subj_names = get_subjects_for(student["Department"], student["Semester"])

    sec("Simulated Parameters", "🔮 Simulation")
    st.markdown('<p style="font-size:12px;color:#5A5A7A;">Move sliders to simulate changes. Actual values shown in brackets.</p>',
                unsafe_allow_html=True)

    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div style="font-size:13px;font-weight:600;color:#A855F7;margin-bottom:12px;">Academic Inputs</div>', unsafe_allow_html=True)
        sim_att   = st.slider(f"Attendance % (actual: {student['Attendance']:.1f}%)", 0, 100, int(student["Attendance"]))
        sim_study = st.slider(f"Study Hours/Day (actual: {student['StudyHours']}h)", 0, 12, int(student["StudyHours"]))
        sim_asgn  = st.slider(f"Assignment Score (actual: {student['AssignmentScore']})", 0, 100, int(student["AssignmentScore"]))
    with c2:
        st.markdown('<div style="font-size:13px;font-weight:600;color:#A855F7;margin-bottom:12px;">Subject Marks (simulated)</div>', unsafe_allow_html=True)
        sim_marks = {}
        for s, label in zip(SUBJECT_COLS, subj_names):
            sim_marks[s] = st.slider(f"{label} (actual: {student[s]:.0f})", 0, 100, int(student[s]))

    # Build simulated row
    sim_row = student.copy()
    sim_row["Attendance"]     = sim_att
    sim_row["StudyHours"]     = sim_study
    sim_row["AssignmentScore"] = sim_asgn
    for s in SUBJECT_COLS:
        sim_row[s] = sim_marks[s]
    sim_avg   = np.mean([sim_marks[s] for s in SUBJECT_COLS])
    sim_grade = assign_grade(sim_avg)
    sim_failed = [s for s in SUBJECT_COLS if sim_marks[s] < PASS_MARK]
    sim_pass  = "Pass" if not sim_failed else "Fail"

    divider()
    sec("Simulation Results", "⚡ SIMULATED")
    st.markdown('<div class="box-warn">⚠️ The values below are <strong>simulated estimates</strong>, not actual marks.</div>',
                unsafe_allow_html=True)

    act_avg   = student["AvgMarks"]
    delta_avg = sim_avg - act_avg
    delta_c   = C["green"] if delta_avg >= 0 else C["red"]
    grade_c   = C.get(sim_grade, C["purple"])
    ps_c      = C["green"] if sim_pass == "Pass" else C["red"]

    kpi_row([
        ("Actual Avg",    f"{act_avg:.1f}",    "current marks",          C["blue"],   "📊"),
        ("Simulated Avg", f"{sim_avg:.1f}",    "⚡ simulated",           grade_c,     "🔮"),
        ("Change",        f"{delta_avg:+.1f}", "marks difference",       delta_c,     "📈"),
        ("Sim Grade",     sim_grade,            "⚡ simulated grade",     grade_c,     "🎓"),
        ("Sim Status",    sim_pass,             "⚡ simulated pass/fail", ps_c,        "✅"),
        ("Failed Subjects", str(len(sim_failed)), "in simulation",       C["red"] if sim_failed else C["green"], "⚠️"),
    ])

    divider()
    c1, c2 = st.columns(2)
    with c1:
        sec("Subject Comparison")
        fig = go.Figure()
        actual_vals = [student[s] for s in SUBJECT_COLS]
        sim_vals    = [sim_marks[s] for s in SUBJECT_COLS]
        fig.add_trace(go.Bar(name="Actual",    x=subj_names, y=actual_vals,
                             marker_color=C["blue"], opacity=0.8))
        fig.add_trace(go.Bar(name="Simulated", x=subj_names, y=sim_vals,
                             marker_color=C["purple"], opacity=0.8))
        fig.add_hline(y=PASS_MARK, line_dash="dash", line_color=C["red"],
                      annotation_text=f"Pass mark ({PASS_MARK})", annotation_font=dict(color=C["red"]))
        fig.update_layout(**DL("Actual vs Simulated Marks"), barmode="group", yaxis_range=[0,115])
        st.plotly_chart(fig, use_container_width=True, theme=None)

    with c2:
        sec("What Changed?")
        changes = []
        if sim_att != student["Attendance"]:
            diff = sim_att - student["Attendance"]
            changes.append(("Attendance", f"{student['Attendance']:.1f}%", f"{sim_att}%", diff))
        if sim_study != student["StudyHours"]:
            diff = sim_study - student["StudyHours"]
            changes.append(("Study Hours", f"{student['StudyHours']}h", f"{sim_study}h", diff))
        if sim_asgn != student["AssignmentScore"]:
            diff = sim_asgn - student["AssignmentScore"]
            changes.append(("Assignment", str(int(student["AssignmentScore"])), str(sim_asgn), diff))
        for s in SUBJECT_COLS:
            if abs(sim_marks[s] - student[s]) > 0.5:
                diff = sim_marks[s] - student[s]
                changes.append((s, f"{student[s]:.0f}", str(sim_marks[s]), diff))

        if changes:
            for item_name, before, after, diff in changes:
                diff_c  = C["green"] if diff >= 0 else C["red"]
                diff_txt = f"+{diff:.0f}" if diff >= 0 else f"{diff:.0f}"
                st.markdown(f'<div style="display:flex;justify-content:space-between;padding:8px 0;'
                            f'border-bottom:1px solid rgba(255,255,255,0.04);font-size:13px;">'
                            f'<span>{item_name}</span>'
                            f'<span style="color:#888;">{before} → <strong style="color:{diff_c};">{after}</strong>'
                            f' <span style="font-size:11px;">({diff_txt})</span></span></div>',
                            unsafe_allow_html=True)
        else:
            st.markdown('<div class="box-info">Move sliders to simulate changes.</div>', unsafe_allow_html=True)

        sec("Simulation Insight")
        if abs(delta_avg) < 0.1:
            st.markdown('<div class="twin-section">No change in predicted performance with current simulation settings.</div>', unsafe_allow_html=True)
        elif delta_avg > 0:
            st.markdown(f'<div class="box-success">✅ These changes could improve your average by <strong>{delta_avg:.1f} marks</strong>!<br>'
                        f'{"That is enough to pass! 🎉" if student["PassStatus"]=="Fail" and sim_pass=="Pass" else ""}</div>',
                        unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="box-danger">⚠️ These changes would decrease your average by <strong>{abs(delta_avg):.1f} marks</strong>.<br>'
                        f'{"Warning: You would fail with these marks!" if sim_pass=="Fail" else ""}</div>',
                        unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: REPORTS & EXPORT
# ══════════════════════════════════════════════════════════════════════════════
def pg_reports(df):
    pghdr("Reports & Export", "Comprehensive performance summaries, analytics reports and data exports")
    if df.empty:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True); return

    ts     = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total  = len(df); am = df["AvgMarks"].mean(); pp = (df["PassStatus"]=="Pass").mean()*100
    aa     = df["Attendance"].mean(); ag = df["AssignmentScore"].mean(); sc = int(df["NeedsSupport"].sum())

    st.markdown(f'<p style="font-size:12.5px;color:#3A3A5A;margin-bottom:18px;">Generated: {ts} · {st.session_state.data_source}</p>',
                unsafe_allow_html=True)

    sec("Summary KPIs")
    kpi_row([
        ("Total Students", str(total),    "analysed",       C["blue"],   "👥"),
        ("Avg Marks",      f"{am:.1f}",   "out of 100",     C["purple"], "⭐"),
        ("Pass Rate",      f"{pp:.1f}%",  f"{int(pp*total/100)} pass",  C["green"],"✅"),
        ("Avg Attendance", f"{aa:.1f}%",  "class avg",      C["amber"],  "📅"),
        ("Avg Assignment", f"{ag:.1f}",   "out of 100",     C["pink"],   "📝"),
        ("Need Support",   str(sc),       "flagged",        C["red"],    "🚨"),
    ])

    t1, t2, t3, t4 = st.tabs(["📊 Summary","📋 Department","📅 Semester","⬇️ Download"])

    with t1:
        sec("Subject Averages")
        st.dataframe(pd.DataFrame({
            "Subject":        SUBJECT_COLS,
            "Average":        [round(df[s].mean(), 2) for s in SUBJECT_COLS],
            "Min":            [int(df[s].min()) for s in SUBJECT_COLS],
            "Max":            [int(df[s].max()) for s in SUBJECT_COLS],
            "Pass Rate (%)":  [round((df[s] >= PASS_MARK).mean() * 100, 1) for s in SUBJECT_COLS],
        }), hide_index=True, use_container_width=True)

        sec("Grade Distribution")
        gd  = df["Grade"].value_counts().reindex(["A","B","C","D","E","F"], fill_value=0)
        gdf = pd.DataFrame({"Grade":gd.index,"Count":gd.values,
                            "Percentage":(gd.values/total*100).round(1),
                            "Range":["90–100","80–89","70–79","50–69","35–49","<35"]})
        st.dataframe(gdf, hide_index=True, use_container_width=True)
        c1, c2 = st.columns(2)
        with c1: st.plotly_chart(ch_grade_dist(df), use_container_width=True, theme=None)
        with c2: st.plotly_chart(ch_pass_fail(df),  use_container_width=True, theme=None)

        sec("Key Observations")
        bs = max(SUBJECT_COLS, key=lambda s: df[s].mean())
        ws = min(SUBJECT_COLS, key=lambda s: df[s].mean())
        obs = [
            f"Best subject: <strong>{bs}</strong> (avg {df[bs].mean():.1f})",
            f"Needs most improvement: <strong>{ws}</strong> (avg {df[ws].mean():.1f})",
            f"Pass rate {pp:.1f}% — " + ("strong." if pp>=80 else "moderate — consider support." if pp>=60 else "intervention recommended."),
            f"Attendance avg {aa:.1f}% — " + ("satisfactory." if aa>=75 else "below 75% threshold."),
            f"Top department: <strong>{df.groupby('Department')['AvgMarks'].mean().idxmax()}</strong>",
        ]
        cr = df["StudyHours"].corr(df["AvgMarks"])
        if cr > 0.3:
            obs.append(f"Positive study-performance correlation ({cr:.2f}).")
        for o in obs:
            st.markdown(f'<div style="padding:7px 0;font-size:14px;color:#D0D0E0;border-bottom:1px solid rgba(255,255,255,0.04);">'
                        f'› {o}</div>', unsafe_allow_html=True)

    with t2:
        sec("Department Report")
        ds = df.groupby("Department").agg(
            Students=("StudentID","count"), AvgMarks=("AvgMarks","mean"),
            PassRate=("PassStatus",lambda x:round((x=="Pass").mean()*100,1)),
            AvgAtt=("Attendance","mean"), AvgStudy=("StudyHours","mean"),
            HighRisk=("WarnPriority",lambda x:(x=="High").sum()),
        ).round(2).reset_index()
        st.dataframe(ds, hide_index=True, use_container_width=True)
        st.plotly_chart(ch_dept(df), use_container_width=True, theme=None)

    with t3:
        sec("Semester Report")
        sw = df.groupby("Semester").agg(
            Students=("StudentID","count"), AvgMarks=("AvgMarks","mean"),
            PassRate=("PassStatus",lambda x:round((x=="Pass").mean()*100,1)),
            AvgAtt=("Attendance","mean"),
        ).round(2).reset_index()
        st.dataframe(sw, hide_index=True, use_container_width=True)
        if df["Department"].nunique() > 1 and df["Semester"].nunique() > 1:
            st.plotly_chart(ch_dept_sem_heatmap(df), use_container_width=True, theme=None)

    with t4:
        sec("Download Options")
        show_cols = ["StudentID","Name","Department","Semester"] + SUBJECT_COLS + \
                    ["Attendance","StudyHours","AssignmentScore","AvgMarks","Grade","PassStatus","WarnPriority","SupportReasons"]
        full = df[show_cols].copy(); full["AvgMarks"] = full["AvgMarks"].round(1)

        d1, d2, d3 = st.columns(3)
        d1.download_button("📥 Full Data (CSV)", full.to_csv(index=False).encode("utf-8"),
                           file_name=f"performance_{datetime.now().strftime('%Y%m%d')}.csv",
                           mime="text/csv", use_container_width=True)
        if sc > 0:
            sd = df[df["NeedsSupport"]][["StudentID","Name","Department","AvgMarks",
                                          "Attendance","PassStatus","WarnPriority","SupportReasons"]].copy()
            sd["AvgMarks"] = sd["AvgMarks"].round(1)
            d2.download_button("📥 Support List (CSV)", sd.to_csv(index=False).encode("utf-8"),
                               file_name="support_list.csv", mime="text/csv", use_container_width=True)

        # Text report
        rpt = "\n".join([
            "ACADEMIQ — STUDENT PERFORMANCE REPORT",
            f"Generated : {ts}", f"Source    : {st.session_state.data_source}", "=" * 60,
            f"Total     : {total}", f"Avg Marks : {am:.2f}", f"Pass Rate : {pp:.1f}%",
            f"Avg Att   : {aa:.1f}%", f"Support   : {sc}", "", "SUBJECT AVERAGES", "─" * 40,
        ] + [f"  {s}: {df[s].mean():.2f}" for s in SUBJECT_COLS] + [
            "", "GRADE DISTRIBUTION", "─" * 40,
        ] + [f"  Grade {g}: {c2_v} ({c2_v/total*100:.1f}%)" for g, c2_v in zip(gd.index, gd.values)] + [
            "", "HIGH-PRIORITY WARNINGS", "─" * 40,
        ] + [f"  {r['Name']} ({r['StudentID']}) — {r['SupportReasons']}"
             for _, r in df[df["WarnPriority"]=="High"].iterrows()])
        d3.download_button("📥 Report (TXT)", rpt.encode("utf-8"),
                           file_name=f"report_{datetime.now().strftime('%Y%m%d')}.txt",
                           mime="text/plain", use_container_width=True)

        # Excel
        if XL_OK:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
                full.to_excel(writer, index=False, sheet_name="All Students")
                ds.to_excel(writer, index=False, sheet_name="Department Report")
                sw.to_excel(writer, index=False, sheet_name="Semester Report")
                if sc > 0:
                    sd.to_excel(writer, index=False, sheet_name="Support List")
            st.download_button("📥 Full Report (Excel)", buf.getvalue(),
                               file_name=f"academiq_report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)
        st.markdown('<div class="box-info">💡 PDF export: use browser Print (Ctrl+P / Cmd+P) → Save as PDF.</div>',
                    unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# PAGE: SETTINGS
# ══════════════════════════════════════════════════════════════════════════════
def pg_settings():
    pghdr("Settings", "Grading system, platform info and data management")

    sec("Grading System")
    st.markdown("""
    <div class="grade-grid">
      <div class="grade-cell" style="border-color:rgba(34,197,94,0.3);">
        <div class="grade-letter" style="color:#22C55E;">A</div>
        <div class="grade-range">90–100</div><div class="grade-desc">Excellent</div>
      </div>
      <div class="grade-cell" style="border-color:rgba(59,130,246,0.3);">
        <div class="grade-letter" style="color:#3B82F6;">B</div>
        <div class="grade-range">80–89</div><div class="grade-desc">Good</div>
      </div>
      <div class="grade-cell" style="border-color:rgba(245,158,11,0.3);">
        <div class="grade-letter" style="color:#F59E0B;">C</div>
        <div class="grade-range">70–79</div><div class="grade-desc">Average</div>
      </div>
      <div class="grade-cell" style="border-color:rgba(249,115,22,0.3);">
        <div class="grade-letter" style="color:#F97316;">D</div>
        <div class="grade-range">50–69</div><div class="grade-desc">Below Avg</div>
      </div>
      <div class="grade-cell" style="border-color:rgba(168,85,247,0.3);">
        <div class="grade-letter" style="color:#A855F7;">E</div>
        <div class="grade-range">35–49</div><div class="grade-desc">Poor</div>
      </div>
      <div class="grade-cell" style="border-color:rgba(239,68,68,0.3);">
        <div class="grade-letter" style="color:#EF4444;">F</div>
        <div class="grade-range">&lt;35</div><div class="grade-desc">Fail</div>
      </div>
    </div>
    <div class="box-info">A student <strong>passes</strong> only when every subject mark is <strong style="color:#22C55E;">35 or above</strong>.</div>""",
                unsafe_allow_html=True)

    sec("About Platform")
    ml_status = "✅ Available" if SK_OK else "❌ Not installed (pip install scikit-learn)"
    pdf_status = "✅ Available" if RL_OK else "❌ Not installed (pip install reportlab)"
    xl_status  = "✅ Available" if XL_OK else "❌ Not installed (pip install xlsxwriter)"
    st.markdown(f"""
    <div style="background:linear-gradient(135deg,rgba(168,85,247,0.08),rgba(99,102,241,0.06));
                border:1px solid rgba(168,85,247,0.2);border-radius:18px;padding:28px 32px;">
      <div style="font-family:'Space Grotesk',sans-serif;font-size:22px;font-weight:700;
                  background:linear-gradient(135deg,#FFFFFF,#C084FC);
                  -webkit-background-clip:text;-webkit-text-fill-color:transparent;
                  background-clip:text;margin-bottom:14px;">AcademIQ v4.0</div>
      <div style="font-size:14px;color:#6A6A8A;line-height:2.0;">
        AI-Powered Student Performance Analytics & Academic Intelligence Platform<br>
        Stack: <strong style="color:#CCC;">Python · Streamlit · Pandas · NumPy · Plotly · scikit-learn</strong><br>
        ML Engine: {ml_status}<br>
        Excel Export: {xl_status}<br>
        PDF Export: {pdf_status}
      </div>
      <div style="margin-top:16px;font-size:12px;color:#3A3A5A;">
        Features: Dashboard · Records · Analytics · Visualizations · Early Warning · AI Prediction ·
        AI Chatbot · Quiz · Goals · Digital Twin · Simulator · Reports
      </div>
    </div>""", unsafe_allow_html=True)

    sec("Required CSV Format")
    _csv_format()

    sec("Data Management")
    if st.session_state.df is not None:
        c1, c2 = st.columns(2)
        with c1:
            if st.button("🗑️ Clear All Data", type="secondary"):
                for k in ["df_raw","df","data_source","chat_history","goals","quiz_history",
                           "quiz_active","quiz_q_idx","quiz_answers","quiz_subject","quiz_questions","quiz_score"]:
                    if k in st.session_state: st.session_state[k] = None if k in ["df_raw","df","data_source"] else \
                                              [] if k in ["chat_history","quiz_history"] else \
                                              {} if k in ["goals"] else False if k=="quiz_active" else 0 if k=="quiz_q_idx" else {}
                st.success("All data cleared."); st.rerun()
        with c2:
            if st.button("🗑️ Clear Chat History", type="secondary"):
                st.session_state.chat_history = []
                st.success("Chat cleared."); st.rerun()
    else:
        st.markdown('<div class="box-info">No data loaded.</div>', unsafe_allow_html=True)



# ══════════════════════════════════════════════════════════════════════════════
# DATA GENERATOR — CURRICULUM & NAME POOLS
# ══════════════════════════════════════════════════════════════════════════════
DG_DEPTS = {
    "CSE":           ["Programming Fundamentals","Data Structures","Algorithms","DBMS","OS","Computer Networks","Software Engineering","AI & ML"],
    "IT":            ["Web Technologies","Networking Basics","Database Systems","Cloud Computing","Cyber Security","Mobile Dev","Data Analytics","DevOps"],
    "AI & DS":       ["Statistics","Machine Learning","Deep Learning","NLP","Computer Vision","Big Data","Data Wrangling","Reinforcement Learning"],
    "Cyber Security":["Network Security","Cryptography","Ethical Hacking","Forensics","Malware Analysis","Cloud Security","Risk Management","Penetration Testing"],
    "ECE":           ["Circuits","Signals & Systems","Digital Electronics","VLSI","Microprocessors","Embedded Systems","Communication Systems","Antenna Theory"],
    "EEE":           ["Electrical Machines","Power Systems","Control Systems","Power Electronics","Switchgear","High Voltage Engg","Smart Grids","Energy Audit"],
    "Mechanical":    ["Engineering Mechanics","Thermodynamics","Fluid Mechanics","Machine Design","Manufacturing","CAD/CAM","Heat Transfer","Robotics"],
    "Civil":         ["Structural Analysis","Concrete Technology","Geotechnical Engg","Transportation Engg","Environmental Engg","Surveying","Irrigation","Construction Mgmt"],
}

DG_FIRST_NAMES = [
    "Aarav","Priya","Rohan","Sneha","Arjun","Kavya","Vikram","Ananya","Rahul","Pooja",
    "Amit","Riya","Karan","Divya","Suresh","Meera","Nikhil","Sana","Deepak","Lakshmi",
    "Siddharth","Preethi","Harish","Neha","Rajesh","Geetha","Arun","Sowmya","Pranav","Isha",
    "Tarun","Anjali","Manoj","Sruthi","Vijay","Aditya","Hema","Ravi","Nithya","Mohan",
    "Saranya","Karthik","Deepika","Vishal","Ramya","Naveen","Keerthi","Suraj","Pavithra","Ashwin",
    "Lavanya","Bharath","Ishaan","Vaishnavi","Tanvi","Yash","Kritika","Sahil","Nisha","Gaurav",
    "Shruti","Varun","Poojitha","Akash","Dhanya","Rohith","Swathi","Girish","Revathi","Prashanth",
    "Bhavana","Lokesh","Charitha","Vinay","Shwetha","Ajay","Renuka","Sunil","Bindhu","Dinesh",
    "Kavitha","Manju","Suma","Ravi Kumar","Sindhu","Hemanth","Tejaswi","Deeksha","Navya","Rahesh",
    "Chaitanya","Vennela","Mahesh","Pavani","Srikanth","Manasa","Kishore","Nandini","Sumanth","Vidya",
]

DG_LAST_NAMES = [
    "Sharma","Patel","Mehta","Reddy","Kumar","Nair","Singh","Iyer","Gupta","Desai",
    "Verma","Joshi","Malhotra","Kapoor","Pillai","Rao","Tiwari","Khan","Nayak","Menon",
    "Roy","Suresh","Balan","Krishnan","Deshpande","Mishra","Ghosh","Yadav","Nambiar","Anand",
    "Bhatt","Sundaram","Shankar","Gopal","Rajan","Krishnamurthy","Balaji","Venkat","Subramanian","Raj",
    "Bose","Murthy","Chauhan","Prakash","Das","Pandey","Shetty","Hegde","Kamath","Naik",
]

DG_BATCHES = ["2021-25","2022-26","2023-27","2024-28","2025-29"]

DEPT_CODE = {
    "CSE":"CS","IT":"IT","AI & DS":"AD","Cyber Security":"CY",
    "ECE":"EC","EEE":"EE","Mechanical":"ME","Civil":"CE",
}

# ── Performance profile definitions ──────────────────────────────────────────
# Each profile is (attendance_range, study_range, marks_mean, marks_std, asgn_range, quiz_range)
PERF_PROFILES = {
    "high":     dict(att=(82,99),  study=(5,9),  m_mean=82, m_std=8,  asgn=(78,98), quiz=(75,98)),
    "average":  dict(att=(68,88),  study=(3,6),  m_mean=62, m_std=10, asgn=(55,80), quiz=(55,80)),
    "low":      dict(att=(45,72),  study=(1,4),  m_mean=38, m_std=12, asgn=(28,58), quiz=(28,58)),
    "risk":     dict(att=(30,60),  study=(0,3),  m_mean=28, m_std=10, asgn=(15,45), quiz=(15,45)),
    "improving":dict(att=(60,85),  study=(3,6),  m_mean=55, m_std=12, asgn=(50,78), quiz=(50,78)),
    "declining":dict(att=(55,80),  study=(2,5),  m_mean=50, m_std=14, asgn=(40,70), quiz=(40,70)),
}

MODE_MIXES = {
    "Balanced Dataset":          {"high":0.25,"average":0.45,"low":0.20,"risk":0.10},
    "High-Performance Dataset":  {"high":0.65,"average":0.25,"low":0.08,"risk":0.02},
    "Low-Performance Dataset":   {"high":0.05,"average":0.20,"low":0.45,"risk":0.30},
    "Mixed Performance Dataset": {"high":0.20,"average":0.30,"low":0.25,"risk":0.15,"improving":0.05,"declining":0.05},
    "Academic Risk Dataset":     {"high":0.03,"average":0.12,"low":0.40,"risk":0.45},
    "Semester Progress Dataset":  {"high":0.20,"average":0.35,"low":0.25,"risk":0.10,"improving":0.05,"declining":0.05},
    "Custom Dataset":            None,  # filled from sliders
}

# ══════════════════════════════════════════════════════════════════════════════
# SYNTHETIC GENERATION ENGINE
# ══════════════════════════════════════════════════════════════════════════════
def _rng_clamp(rng, lo, hi, dtype=float):
    v = float(np.clip(rng.normal(0,1)*0.5+0.5, 0, 1)) * (hi-lo) + lo
    return int(round(v)) if dtype==int else round(v, 1)

def _gen_single_student(rng, idx, dept, year, sem, batch, n_subjects, profile_key,
                        existing_ids, perf_profiles, subject_pool, add_missing=False, add_outlier=False):
    """Generate one realistic student row."""
    prof   = perf_profiles[profile_key]
    att_lo, att_hi   = prof["att"]
    std_lo, std_hi   = prof["study"]
    m_mean, m_std    = prof["m_mean"], prof["m_std"]
    asgn_lo, asgn_hi = prof["asgn"]
    quiz_lo, quiz_hi = prof["quiz"]

    # Name
    first = rng.choice(DG_FIRST_NAMES)
    last  = rng.choice(DG_LAST_NAMES)
    name  = f"{first} {last}"

    # Unique register number
    dept_c = DEPT_CODE.get(dept, dept[:2].upper())
    while True:
        reg_num = f"{dept_c}{str(year)}{str(batch[-2:])}{str(rng.integers(1000,9999))}"
        sid     = f"SYN-{reg_num}"
        if sid not in existing_ids:
            existing_ids.add(sid)
            break

    # Attendance — drives marks loosely
    attendance = round(float(np.clip(rng.normal((att_lo+att_hi)/2, (att_hi-att_lo)/4), att_lo, att_hi)), 1)

    # Study hours — correlated weakly with attendance
    study_base  = (std_lo+std_hi)/2 + (attendance-75)/25 * ((std_hi-std_lo)/4)
    study_hours = round(float(np.clip(rng.normal(study_base,(std_hi-std_lo)/4), std_lo, std_hi)), 1)

    # Subject marks — attendance + study hours add gentle noise
    att_boost  = (attendance - 75) / 25 * 5    # ±5 mark influence
    study_boost = (study_hours - 4) / 4 * 4    # ±4 mark influence
    subjects   = subject_pool[:n_subjects]

    marks = {}
    for s in SUBJECT_COLS:
        raw = rng.normal(m_mean + att_boost + study_boost, m_std)
        raw = float(np.clip(raw, 0, 100))
        if add_missing and rng.random() < 0.04:   raw = np.nan
        if add_outlier  and rng.random() < 0.03:  raw = float(rng.choice([0, 1, 100, 99]))
        marks[s] = round(raw, 1) if not np.isnan(raw) else np.nan

    # Derived scores
    asgn  = _rng_clamp(rng, asgn_lo, asgn_hi, int)
    quiz  = _rng_clamp(rng, quiz_lo, quiz_hi,  int)
    pract = _rng_clamp(rng, max(30, asgn_lo-5), min(100, asgn_hi+5), int)

    # Sem exam marks ≈ 60% of internal
    sem_exam = {s: int(np.clip(rng.normal(v*0.6, 5), 0, 60)) if not np.isnan(v) else np.nan
                for s, v in marks.items()}

    # GPA — based on avg marks
    valid_marks = [v for v in marks.values() if not np.isnan(v)]
    avg_m = np.mean(valid_marks) if valid_marks else 0
    gpa   = round(float(np.clip(avg_m / 100 * 4 + rng.normal(0, 0.1), 0.0, 4.0)), 2)
    cgpa  = round(float(np.clip(gpa + rng.normal(0, 0.15), 0.0, 4.0)), 2)

    # Pass / Fail
    failed_subs = [s for s, v in marks.items() if not np.isnan(v) and v < PASS_MARK]
    pass_status = "Pass" if not failed_subs else "Fail"

    # Category
    if avg_m >= 80:   cat = "Distinction"
    elif avg_m >= 65: cat = "First Class"
    elif avg_m >= 50: cat = "Second Class"
    elif avg_m >= 35: cat = "Pass Class"
    else:             cat = "Fail"

    row = {
        "StudentID":        sid,
        "RegisterNumber":   reg_num,
        "Name":             name,
        "Department":       dept,
        "AcademicYear":     year,
        "Semester":         sem,
        "Batch":            batch,
        "Attendance":       attendance,
        "StudyHours":       study_hours,
        "AssignmentScore":  asgn,
        "QuizScore":        quiz,
        "PracticalMarks":   pract,
        "GPA":              gpa,
        "CGPA":             cgpa,
        "PassStatus":       pass_status,
        "Category":         cat,
        "PerformanceProfile": profile_key,
        "IsSynthetic":      True,
    }
    row.update(marks)
    # Sem exam columns  (not in SUBJECT_COLS but extra info)
    for s, v in sem_exam.items():
        row[f"SemExam_{s}"] = v

    return row

def generate_synthetic_batch(n, dept, year, sem, batch, n_subjects,
                              mode, seed, add_missing, add_outlier,
                              custom_mix=None):
    """Return a DataFrame of n synthetic student rows."""
    rng = np.random.default_rng(seed)
    mix = custom_mix if mode == "Custom Dataset" and custom_mix else MODE_MIXES[mode]

    # Build profile list weighted by mix
    profiles = list(mix.keys())
    weights  = np.array(list(mix.values()), dtype=float)
    weights /= weights.sum()
    chosen_profiles = rng.choice(profiles, size=n, p=weights)

    subject_pool = DG_DEPTS.get(dept, list(DG_DEPTS.values())[0])
    existing_ids = set()
    rows = []
    for i, pk in enumerate(chosen_profiles):
        row = _gen_single_student(
            rng, i, dept, year, sem, batch, n_subjects, pk,
            existing_ids, PERF_PROFILES, subject_pool,
            add_missing, add_outlier
        )
        rows.append(row)
    return pd.DataFrame(rows)

def _dg_to_main_format(gen_df):
    """
    Convert generator-format DataFrame to the 12-column format
    expected by validate_and_clean / compute_derived.
    Fills missing SUBJECT_COLS with column median (or 50).
    Marks with [SYN] prefix in Name for visibility.
    """
    out = pd.DataFrame()
    out["StudentID"]       = gen_df["StudentID"]
    out["Name"]            = "[SYN] " + gen_df["Name"]
    out["Department"]      = gen_df["Department"]
    out["Semester"]        = gen_df["Semester"].astype(int)
    for s in SUBJECT_COLS:
        if s in gen_df.columns:
            col = pd.to_numeric(gen_df[s], errors="coerce")
            out[s] = col.fillna(col.median() if col.notna().any() else 50).clip(0,100).round(1)
        else:
            out[s] = 50.0
    out["Attendance"]      = gen_df["Attendance"].clip(0,100)
    out["StudyHours"]      = gen_df["StudyHours"].clip(0,24)
    out["AssignmentScore"] = gen_df["AssignmentScore"].clip(0,100)
    return out

# ══════════════════════════════════════════════════════════════════════════════
# PAGE: DATA GENERATOR
# ══════════════════════════════════════════════════════════════════════════════
def pg_datagen():
    pghdr("🧬 Intelligent Data Generator",
          "Generate realistic synthetic student datasets for analysis, demos and ML training")

    st.markdown("""
    <div class="box-info">
    <strong>⚠️ Synthetic Data Notice:</strong> All records generated here are clearly labelled
    <code>[SYN]</code> and tracked separately. They are never mixed silently with real student
    records, and ML predictions trained solely on synthetic data are explicitly disclosed.
    </div>""", unsafe_allow_html=True)

    # ── CONFIGURATION PANEL ──────────────────────────────────────────────────
    sec("⚙️ Generation Settings")

    cfg_col, ctrl_col = st.columns([3, 1])

    with cfg_col:
        r1c1, r1c2, r1c3, r1c4 = st.columns(4)

        dept = r1c1.selectbox("Department",
                              list(DG_DEPTS.keys()), index=0, key="dg_dept")

        count_opt = r1c2.selectbox("Number of Students",
                                   ["10","50","100","500","1000","Custom"], index=1, key="dg_count_opt")
        if count_opt == "Custom":
            n_students = r1c2.number_input("Custom count", 1, 5000, 200, key="dg_custom_n")
        else:
            n_students = int(count_opt)

        year = r1c3.selectbox("Academic Year", [1, 2, 3, 4],
                              format_func=lambda x: f"{x}{'st' if x==1 else 'nd' if x==2 else 'rd' if x==3 else 'th'} Year",
                              key="dg_year")
        sem  = r1c4.selectbox("Semester", list(range(1, 9)), index=(year-1)*2, key="dg_sem")

        r2c1, r2c2, r2c3, r2c4 = st.columns(4)
        batch     = r2c1.selectbox("Batch", DG_BATCHES, key="dg_batch")
        n_subj    = r2c2.slider("Subjects per Student", 3, 8, 5, key="dg_nsubj")
        gen_mode  = r2c3.selectbox("Generation Mode", list(MODE_MIXES.keys()), key="dg_mode")
        seed_val  = r2c4.number_input("Random Seed", 0, 99999, 42, key="dg_seed_inp")

        # Custom mix sliders
        custom_mix = None
        if gen_mode == "Custom Dataset":
            st.markdown('<p style="font-size:12px;color:#5A5A7A;margin:10px 0 4px;">Custom performance mix (must total 100%)</p>',
                        unsafe_allow_html=True)
            mx_cols = st.columns(6)
            mx_high = mx_cols[0].slider("High %",     0,100, 20, key="dg_mx_hi")
            mx_avg  = mx_cols[1].slider("Average %",  0,100, 35, key="dg_mx_av")
            mx_low  = mx_cols[2].slider("Low %",      0,100, 25, key="dg_mx_lo")
            mx_risk = mx_cols[3].slider("Risk %",     0,100, 10, key="dg_mx_ri")
            mx_imp  = mx_cols[4].slider("Improving %",0,100,  5, key="dg_mx_im")
            mx_dec  = mx_cols[5].slider("Declining %",0,100,  5, key="dg_mx_de")
            total_pct = mx_high+mx_avg+mx_low+mx_risk+mx_imp+mx_dec
            if total_pct != 100:
                st.warning(f"Mix totals {total_pct}% — will be normalised to 100% at generation time.")
            raw_mix = {"high":mx_high,"average":mx_avg,"low":mx_low,
                       "risk":mx_risk,"improving":mx_imp,"declining":mx_dec}
            custom_mix = {k:v for k,v in raw_mix.items() if v>0}

        r3c1, r3c2 = st.columns(2)
        add_missing = r3c1.checkbox("Include missing values (data-cleaning demo)", value=False, key="dg_miss")
        add_outlier = r3c2.checkbox("Include outliers (data-cleaning demo)",       value=False, key="dg_out")

    with ctrl_col:
        st.markdown("<br><br>", unsafe_allow_html=True)
        # Show current subject preview
        subj_pool = DG_DEPTS.get(dept, [])[:n_subj]
        st.markdown(f"""
        <div class="twin-section">
          <div style="font-size:10px;color:#5A5A7A;text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;">
            Subjects for {dept}</div>
          {''.join(f'<div style="font-size:12px;padding:3px 0;color:#C084FC;">• {s}</div>' for s in subj_pool)}
        </div>""", unsafe_allow_html=True)

    divider()

    # ── ACTION BUTTONS ───────────────────────────────────────────────────────
    sec("🎛️ Controls")
    b1, b2, b3, b4, b5 = st.columns(5)

    gen_clicked    = b1.button("⚡ Generate Data",     use_container_width=True, key="dg_gen")
    regen_clicked  = b2.button("🔄 Regenerate",        use_container_width=True, key="dg_regen")
    add_clicked    = b3.button("➕ Add More Students",  use_container_width=True, key="dg_add",
                               disabled=(st.session_state.dg_preview is None))
    save_clicked   = b4.button("💾 Save to Analytics", use_container_width=True, key="dg_save",
                               disabled=(st.session_state.dg_preview is None))
    clear_clicked  = b5.button("🗑️ Clear Generated",   use_container_width=True, key="dg_clear",
                               disabled=(st.session_state.dg_preview is None))

    # ── GENERATE ─────────────────────────────────────────────────────────────
    if gen_clicked or regen_clicked:
        with st.spinner(f"Generating {n_students} synthetic students…"):
            new_seed = seed_val if not regen_clicked else seed_val + 1
            st.session_state.dg_seed = new_seed
            gen_df = generate_synthetic_batch(
                n=n_students, dept=dept, year=year, sem=sem,
                batch=batch, n_subjects=n_subj,
                mode=gen_mode, seed=new_seed,
                add_missing=add_missing, add_outlier=add_outlier,
                custom_mix=custom_mix,
            )
        st.session_state.dg_preview = gen_df
        st.session_state.dg_saved   = False
        st.session_state.dg_config  = dict(dept=dept, year=year, sem=sem, batch=batch,
                                           n_subj=n_subj, mode=gen_mode, seed=new_seed,
                                           n_students=n_students)
        st.success(f"✅ Generated {len(gen_df)} synthetic students. Preview below — click **Save to Analytics** to load into the platform.")
        st.rerun()

    # ── ADD MORE ─────────────────────────────────────────────────────────────
    if add_clicked and st.session_state.dg_preview is not None:
        with st.spinner(f"Generating {n_students} additional students…"):
            extra = generate_synthetic_batch(
                n=n_students, dept=dept, year=year, sem=sem,
                batch=batch, n_subjects=n_subj,
                mode=gen_mode, seed=seed_val + 999,
                add_missing=add_missing, add_outlier=add_outlier,
                custom_mix=custom_mix,
            )
        # Avoid duplicate IDs
        existing = set(st.session_state.dg_preview["StudentID"].tolist())
        extra = extra[~extra["StudentID"].isin(existing)]
        st.session_state.dg_preview = pd.concat(
            [st.session_state.dg_preview, extra], ignore_index=True)
        st.session_state.dg_saved = False
        st.success(f"✅ Added {len(extra)} more students (total: {len(st.session_state.dg_preview)}).")
        st.rerun()

    # ── SAVE ─────────────────────────────────────────────────────────────────
    if save_clicked and st.session_state.dg_preview is not None:
        gen_df    = st.session_state.dg_preview
        main_fmt  = _dg_to_main_format(gen_df)

        # Decide: append or replace synthetic
        existing_raw = st.session_state.df_raw
        if existing_raw is not None:
            # Keep real records (not tagged [SYN]), append new synthetic
            real_records = existing_raw[~existing_raw["Name"].astype(str).str.startswith("[SYN]")]
            merged_raw   = pd.concat([real_records, main_fmt], ignore_index=True)
        else:
            merged_raw = main_fmt

        warns = load_data_into_state(merged_raw,
            f"Synthetic + Real ({len(merged_raw)} students)")
        st.session_state.dg_saved = True

        # Log to history
        cfg = st.session_state.dg_config
        st.session_state.dg_history.append({
            "Timestamp":  datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Department": cfg.get("dept",""),
            "Mode":       cfg.get("mode",""),
            "Generated":  len(gen_df),
            "Seed":       cfg.get("seed",""),
        })
        st.success(f"✅ {len(main_fmt)} synthetic records saved to analytics. All charts and predictions are now updated.")
        st.rerun()

    # ── CLEAR ────────────────────────────────────────────────────────────────
    if clear_clicked:
        st.session_state.dg_preview = None
        st.session_state.dg_saved   = False
        # Also strip synthetic records from live data
        if st.session_state.df_raw is not None:
            real = st.session_state.df_raw[
                ~st.session_state.df_raw["Name"].astype(str).str.startswith("[SYN]")
            ].reset_index(drop=True)
            if len(real) > 0:
                load_data_into_state(real, "Real Data Only")
            else:
                st.session_state.df_raw      = None
                st.session_state.df          = None
                st.session_state.data_source = None
        st.success("🗑️ Synthetic records cleared. Real student records preserved.")
        st.rerun()

    # ── PREVIEW ──────────────────────────────────────────────────────────────
    if st.session_state.dg_preview is not None:
        gen_df = st.session_state.dg_preview
        divider()

        # Summary KPIs
        sec("📊 Generation Summary", f"{len(gen_df)} records")
        valid_marks = []
        for s in SUBJECT_COLS:
            if s in gen_df.columns:
                valid_marks.extend(pd.to_numeric(gen_df[s], errors="coerce").dropna().tolist())
        avg_m    = round(np.mean(valid_marks), 1) if valid_marks else 0
        avg_att  = round(gen_df["Attendance"].mean(), 1)
        pass_pct = round((gen_df["PassStatus"] == "Pass").mean() * 100, 1)
        avg_gpa  = round(gen_df["GPA"].mean(), 2)
        kpi_row([
            ("Students",     str(len(gen_df)),   "generated",           C["purple"], "🧬"),
            ("Avg Marks",    str(avg_m),          "simulated average",   C["blue"],   "📊"),
            ("Avg Attend.",  f"{avg_att}%",       "simulated",           C["amber"],  "📅"),
            ("Pass Rate",    f"{pass_pct}%",      "simulated",           C["green"],  "✅"),
            ("Avg GPA",      str(avg_gpa),        "out of 4.0",          C["teal"],   "🎓"),
            ("Saved",        "Yes" if st.session_state.dg_saved else "No",
                             "to analytics",
                             C["green"] if st.session_state.dg_saved else C["red"],  "💾"),
        ])

        # Profile breakdown
        divider()
        c1, c2 = st.columns(2)
        with c1:
            sec("Performance Profile Mix")
            prof_counts = gen_df["PerformanceProfile"].value_counts().reset_index()
            prof_counts.columns = ["Profile","Count"]
            prof_counts["Pct"] = (prof_counts["Count"]/len(gen_df)*100).round(1)
            fig_mix = go.Figure(go.Bar(
                x=prof_counts["Profile"], y=prof_counts["Count"],
                marker=dict(color=PALETTE[:len(prof_counts)], opacity=0.9),
                text=prof_counts["Pct"].apply(lambda x: f"{x}%"),
                textposition="outside",
                textfont=dict(color="#FFF", size=12),
            ))
            fig_mix.update_layout(**DL("Profile Distribution", h=320))
            st.plotly_chart(fig_mix, use_container_width=True, theme=None)

        with c2:
            sec("Category Breakdown")
            cat_counts = gen_df["Category"].value_counts().reset_index()
            cat_counts.columns = ["Category","Count"]
            cat_clrs = {
                "Distinction": C["green"],"First Class": C["blue"],
                "Second Class": C["amber"],"Pass Class": C["purple"],
                "Fail": C["red"],
            }
            fig_cat = go.Figure(go.Pie(
                labels=cat_counts["Category"], values=cat_counts["Count"],
                hole=0.5,
                marker=dict(colors=[cat_clrs.get(c, C["gray"]) for c in cat_counts["Category"]],
                            line=dict(color="#070710", width=2)),
                textinfo="label+percent",
                textfont=dict(color="#FFF", size=12),
            ))
            fig_cat.update_layout(**DL("Academic Categories", h=320))
            st.plotly_chart(fig_cat, use_container_width=True, theme=None)

        # Marks distribution
        sec("Marks Distribution (Simulated)")
        c3, c4 = st.columns(2)
        with c3:
            # Subject averages
            subj_avgs = {}
            for s in SUBJECT_COLS:
                if s in gen_df.columns:
                    subj_avgs[s] = round(pd.to_numeric(gen_df[s], errors="coerce").mean(), 1)
            if subj_avgs:
                fig_sa = go.Figure()
                for i, (s, v) in enumerate(subj_avgs.items()):
                    fig_sa.add_trace(go.Bar(
                        x=[s], y=[v], name=s,
                        marker=dict(color=PALETTE[i % len(PALETTE)], opacity=0.9),
                        text=[f"{v}"], textposition="outside",
                        textfont=dict(color="#FFF", size=12),
                        showlegend=False,
                    ))
                fig_sa.update_layout(**DL("Subject-wise Avg (Simulated)", h=320),
                                     yaxis_range=[0, 110])
                st.plotly_chart(fig_sa, use_container_width=True, theme=None)
        with c4:
            # Attendance histogram
            fig_att = go.Figure(go.Histogram(
                x=gen_df["Attendance"], nbinsx=20,
                marker=dict(color=C["amber"], opacity=0.85, line=dict(width=0)),
                hovertemplate="Attendance: %{x}%<br>Count: %{y}<extra></extra>",
            ))
            fig_att.add_vline(x=75, line_dash="dash", line_color=C["red"],
                              annotation_text="75% min", annotation_font=dict(color=C["red"]))
            fig_att.update_layout(**DL("Attendance Distribution (Simulated)", h=320))
            st.plotly_chart(fig_att, use_container_width=True, theme=None)

        # Full preview table
        divider()
        sec("📋 Dataset Preview")

        # Display columns — keep it clean
        preview_cols = ["StudentID","RegisterNumber","Name","Department","AcademicYear",
                        "Semester","Batch","Attendance","StudyHours","AssignmentScore",
                        "QuizScore","PracticalMarks","GPA","CGPA",
                        "PassStatus","Category","PerformanceProfile"] + SUBJECT_COLS
        preview_cols = [c for c in preview_cols if c in gen_df.columns]
        st.dataframe(gen_df[preview_cols], hide_index=True, use_container_width=True,
                     column_config={
                         "Attendance":    st.column_config.ProgressColumn("Attendance %", min_value=0, max_value=100, format="%.1f%%"),
                         "GPA":           st.column_config.NumberColumn("GPA", format="%.2f"),
                         "CGPA":          st.column_config.NumberColumn("CGPA", format="%.2f"),
                         "IsSynthetic":   st.column_config.CheckboxColumn("Synthetic"),
                     })

        # Edit individual generated records
        divider()
        sec("✏️ Edit Generated Record")
        edit_sid = st.selectbox("Select record to edit",
                                ["-- Select --"] + gen_df["StudentID"].tolist(), key="dg_edit_sel")
        if edit_sid != "-- Select --":
            rec_idx = gen_df[gen_df["StudentID"] == edit_sid].index[0]
            rec     = gen_df.loc[rec_idx]
            with st.form("dg_edit_form"):
                ec = st.columns(4)
                e_name  = ec[0].text_input("Name",        value=str(rec["Name"]))
                e_att   = ec[1].number_input("Attendance %", 0.0, 100.0, float(rec["Attendance"]))
                e_study = ec[2].number_input("Study Hours",  0.0, 12.0,  float(rec["StudyHours"]))
                e_asgn  = ec[3].number_input("Assignment",   0, 100, int(rec["AssignmentScore"]))
                em = st.columns(5)
                e_marks = {}
                for i, s in enumerate(SUBJECT_COLS):
                    cur = float(rec[s]) if s in rec.index and not np.isnan(float(rec[s])) else 50.0
                    e_marks[s] = em[i].number_input(s, 0, 100, int(cur))
                if st.form_submit_button("💾 Update Record", use_container_width=True):
                    st.session_state.dg_preview.at[rec_idx, "Name"]           = e_name
                    st.session_state.dg_preview.at[rec_idx, "Attendance"]     = e_att
                    st.session_state.dg_preview.at[rec_idx, "StudyHours"]     = e_study
                    st.session_state.dg_preview.at[rec_idx, "AssignmentScore"]= e_asgn
                    for s in SUBJECT_COLS:
                        st.session_state.dg_preview.at[rec_idx, s]            = e_marks[s]
                    st.session_state.dg_saved = False
                    st.success("Record updated. Re-save to analytics to apply changes.")
                    st.rerun()

        # ── EXPORT BUTTONS ───────────────────────────────────────────────────
        divider()
        sec("⬇️ Export Generated Data")
        ex1, ex2, ex3 = st.columns(3)

        # CSV export (full rich format)
        csv_bytes = gen_df[preview_cols].to_csv(index=False).encode("utf-8")
        ex1.download_button("📥 Export CSV",
                            data=csv_bytes,
                            file_name=f"synthetic_{dept.replace(' ','_')}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                            mime="text/csv", use_container_width=True)

        # Excel export
        if XL_OK:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
                gen_df[preview_cols].to_excel(writer, index=False, sheet_name="Synthetic Students")
                # Second sheet: profile summary
                prof_counts.to_excel(writer, index=False, sheet_name="Profile Summary")
                cat_counts.to_excel(writer, index=False, sheet_name="Category Summary")
            ex2.download_button("📥 Export Excel",
                                data=buf.getvalue(),
                                file_name=f"synthetic_{dept.replace(' ','_')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True)
        else:
            ex2.info("xlsxwriter not installed")

        # Main-format CSV (compatible with Upload CSV)
        main_fmt_csv = _dg_to_main_format(gen_df).to_csv(index=False).encode("utf-8")
        ex3.download_button("📥 Export (Upload-Compatible CSV)",
                            data=main_fmt_csv,
                            file_name=f"synthetic_upload_fmt_{datetime.now().strftime('%Y%m%d')}.csv",
                            mime="text/csv", use_container_width=True)

    # ── GENERATION HISTORY ───────────────────────────────────────────────────
    if st.session_state.dg_history:
        divider()
        sec("📜 Generation History", f"{len(st.session_state.dg_history)} sessions")
        hist_df = pd.DataFrame(st.session_state.dg_history)
        st.dataframe(hist_df, hide_index=True, use_container_width=True)
        if st.button("🗑️ Clear History", key="dg_clr_hist", use_container_width=False):
            st.session_state.dg_history = []
            st.rerun()

    # ── DISCLAIMER ───────────────────────────────────────────────────────────
    divider()
    st.markdown("""
    <div class="box-warn" style="font-size:12px;">
    <strong>Synthetic Data Disclaimer:</strong>
    All generated records are labelled <code>[SYN]</code> in the Name field and tagged
    <code>IsSynthetic=True</code> internally.  They are designed for demonstration, testing
    and educational purposes only.  Any ML model trained exclusively on this data should
    not be presented as a validated real-world predictor.  Real student records are never
    overwritten by this module.
    </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN ENTRYPOINT
# ══════════════════════════════════════════════════════════════════════════════
def main():
    inject_css()
    init_state()
    page, depts, sems, name = render_sidebar()

    dff = get_df()
    if not dff.empty:
        df = apply_filters(dff, depts, sems, name)
        if len(df) < len(dff):
            st.caption(f"Showing {len(df)} of {len(dff)} students (filters active)")
    else:
        df = dff

    p = page.strip()

    if   "Dashboard"             in p: pg_dashboard(df)
    elif "Student Records"       in p: pg_records(df)
    elif "Performance Analytics" in p: pg_analytics(df)
    elif "Data Visualizations"   in p: pg_visualizations(df)
    elif "Early Warning"         in p: pg_early_warning(df)
    elif "AI Prediction"         in p: pg_prediction(df)
    elif "AI Academic Assistant" in p: pg_chatbot(df)
    elif "Smart Quiz"            in p: pg_quiz(df)
    elif "Goal Tracker"          in p: pg_goals(df)
    elif "Digital Academic Twin" in p: pg_twin(df)
    elif "What-If Simulator"     in p: pg_simulator(df)
    elif "Reports"               in p: pg_reports(df)
    elif "Data Generator"        in p: pg_datagen()
    elif "Settings"              in p: pg_settings()

if __name__ == "__main__":
    main()
