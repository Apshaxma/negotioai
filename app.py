import streamlit as st
import random
import io
import re
from datetime import datetime

# ── Optional imports (graceful fallback) ─────────────────────────────────────
try:
    import PyPDF2
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    from docx import Document
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

# ══════════════════════════════════════════════════════════════════════════════
#  PAGE CONFIG
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="NegotioAI – Negotiation Coach",
    page_icon="💬",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ══════════════════════════════════════════════════════════════════════════════
#  CUSTOM CSS
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Sans:wght@300;400;500&display=swap');

/* ── Root palette ────────────────────────────── */
:root {
    --bg:        #0d0f14;
    --surface:   #151820;
    --surface2:  #1c2030;
    --border:    #252a3a;
    --accent:    #e8c84a;
    --accent2:   #4a9eff;
    --danger:    #ff5a5a;
    --success:   #4ade80;
    --text:      #e8eaf0;
    --muted:     #6b7280;
    --radius:    12px;
}

/* ── Global reset ───────────────────────────── */
html, body, [data-testid="stAppViewContainer"] {
    background: var(--bg) !important;
    color: var(--text) !important;
    font-family: 'DM Sans', sans-serif !important;
}

[data-testid="stSidebar"] {
    background: var(--surface) !important;
    border-right: 1px solid var(--border) !important;
}

/* ── Header ─────────────────────────────────── */
.nego-header {
    text-align: center;
    padding: 2rem 0 1.5rem;
}
.nego-header h1 {
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 2.6rem;
    letter-spacing: -0.02em;
    background: linear-gradient(135deg, var(--accent) 0%, #f5a623 50%, var(--accent2) 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
    margin: 0;
}
.nego-header p {
    color: var(--muted);
    font-size: 1rem;
    margin-top: 0.4rem;
}

/* ── Section labels ─────────────────────────── */
.section-label {
    font-family: 'Syne', sans-serif;
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.14em;
    text-transform: uppercase;
    color: var(--accent);
    margin-bottom: 0.6rem;
}

/* ── Cards ───────────────────────────────────── */
.card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1.2rem 1.4rem;
    margin-bottom: 1rem;
}
.card-highlight {
    border-color: var(--accent) !important;
}

/* ── Profile badge ───────────────────────────── */
.profile-badge {
    background: linear-gradient(135deg, #1c2030 0%, #1a2040 100%);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1rem 1.2rem;
    margin-bottom: 1rem;
    display: flex;
    align-items: center;
    gap: 0.8rem;
}
.profile-icon { font-size: 2rem; }
.profile-info small { color: var(--muted); font-size: 0.78rem; }
.profile-info strong { font-family: 'Syne', sans-serif; font-size: 0.95rem; }

/* ── Scenario chip ───────────────────────────── */
.scenario-chip {
    display: inline-flex;
    align-items: center;
    gap: 0.4rem;
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 999px;
    padding: 0.35rem 0.9rem;
    font-size: 0.82rem;
    color: var(--accent);
    font-family: 'Syne', sans-serif;
    font-weight: 600;
    margin-bottom: 1rem;
}

/* ── Chat bubbles ────────────────────────────── */
[data-testid="stChatMessage"] {
    background: transparent !important;
    padding: 0.3rem 0 !important;
}

/* ── Feedback panel ──────────────────────────── */
.feedback-panel {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1.4rem;
    margin-top: 1rem;
}
.feedback-title {
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    font-size: 1rem;
    color: var(--accent);
    margin-bottom: 1rem;
    display: flex;
    align-items: center;
    gap: 0.5rem;
}
.score-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    background: var(--surface2);
    border-radius: 8px;
    padding: 0.6rem 0.9rem;
    margin-bottom: 0.5rem;
}
.score-label { font-size: 0.82rem; color: var(--muted); }
.score-value { font-family: 'Syne', sans-serif; font-weight: 700; font-size: 1rem; }
.strength-weak   { color: var(--danger); }
.strength-medium { color: var(--accent); }
.strength-strong { color: var(--success); }

.feedback-item {
    border-left: 3px solid var(--accent);
    padding: 0.5rem 0.8rem;
    background: var(--surface2);
    border-radius: 0 8px 8px 0;
    margin-bottom: 0.5rem;
    font-size: 0.85rem;
    color: var(--text);
}
.feedback-item.warn  { border-color: var(--danger); }
.feedback-item.good  { border-color: var(--success); }
.feedback-item.tip   { border-color: var(--accent2); }

/* ── Turn counter badge ──────────────────────── */
.turn-badge {
    font-size: 0.75rem;
    color: var(--muted);
    text-align: right;
    margin-bottom: 0.5rem;
}

/* ── Streamlit overrides ─────────────────────── */
div[data-testid="stSelectbox"] > div { background: var(--surface2) !important; border-color: var(--border) !important; }
div[data-testid="stTextInput"] > div { background: var(--surface2) !important; border-color: var(--border) !important; }
div[data-testid="stTextArea"] > div { background: var(--surface2) !important; border-color: var(--border) !important; }
div[data-testid="stNumberInput"] > div { background: var(--surface2) !important; border-color: var(--border) !important; }

.stButton > button {
    background: var(--surface2) !important;
    border: 1px solid var(--border) !important;
    color: var(--text) !important;
    border-radius: 8px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-size: 0.85rem !important;
    transition: all 0.2s !important;
}
.stButton > button:hover {
    border-color: var(--accent) !important;
    color: var(--accent) !important;
}

.stDownloadButton > button {
    background: linear-gradient(135deg, #1e2940 0%, #1a3060 100%) !important;
    border: 1px solid var(--accent2) !important;
    color: var(--accent2) !important;
    border-radius: 8px !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 600 !important;
}

label { color: var(--muted) !important; font-size: 0.82rem !important; }

/* ── Warning / info ──────────────────────────── */
.warn-box {
    background: #1a1010;
    border: 1px solid #4a1a1a;
    border-radius: 8px;
    padding: 0.7rem 1rem;
    color: #ff9090;
    font-size: 0.85rem;
}

/* divider */
.divider { height: 1px; background: var(--border); margin: 1.2rem 0; }

/* ── Chat area wrapper ───────────────────────── */
.chat-area-wrap {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1rem;
    min-height: 300px;
    max-height: 520px;
    overflow-y: auto;
    margin-bottom: 0.5rem;
}

/* hide default streamlit menu / footer */
#MainMenu, footer { visibility: hidden; }

/* ── Tip box ─────────────────────────────────── */
.tip-box {
    background: #111820;
    border: 1px dashed var(--accent2);
    border-radius: 8px;
    padding: 0.6rem 1rem;
    font-size: 0.8rem;
    color: var(--muted);
    margin-bottom: 0.8rem;
}
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
#  SESSION STATE
# ══════════════════════════════════════════════════════════════════════════════
def init_state():
    defaults = {
        "conversation": [],
        "user_profile": None,
        "scenario": "Salary Negotiation",
        "feedback": None,
        "turn_count": 0,
        "profile_set": False,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()

# ══════════════════════════════════════════════════════════════════════════════
#  FILE EXTRACTION
# ══════════════════════════════════════════════════════════════════════════════
def extract_pdf_text(file_bytes: bytes) -> str:
    if not PDF_OK:
        return ""
    try:
        reader = PyPDF2.PdfReader(io.BytesIO(file_bytes))
        return " ".join(page.extract_text() or "" for page in reader.pages)
    except Exception:
        return ""

def extract_docx_text(file_bytes: bytes) -> str:
    if not DOCX_OK:
        return ""
    try:
        doc = Document(io.BytesIO(file_bytes))
        return " ".join(p.text for p in doc.paragraphs)
    except Exception:
        return ""

def parse_profile_from_text(text: str) -> dict:
    """Very simple keyword extraction from resume text."""
    text_lower = text.lower()
    skill_keywords = [
        "python","java","javascript","react","sql","excel","leadership",
        "communication","project management","data analysis","machine learning",
        "marketing","design","ux","product","agile","scrum","cloud","aws","azure",
        "node","django","flutter","android","ios","devops","finance","accounting",
    ]
    found = [s for s in skill_keywords if s in text_lower]
    years_match = re.search(r'(\d+)\+?\s*years?\s*(of\s*)?(experience|exp)', text_lower)
    years = int(years_match.group(1)) if years_match else 2
    return {
        "skills": ", ".join(found[:8]) if found else "General professional skills",
        "experience": years,
        "role": "Professional",
    }

# ══════════════════════════════════════════════════════════════════════════════
#  NEGOTIATION ENGINE  (rule-based, no API)
# ══════════════════════════════════════════════════════════════════════════════
SALARY_RESPONSES = [
    "With only {experience} year(s) of experience, how do you justify that number? What sets you apart from other candidates?",
    "Our budget is firm. Can you walk me through exactly what value you bring that warrants this salary?",
    "We've seen candidates with stronger track records asking for less. What makes you worth more?",
    "I appreciate your confidence, but that's 15% above our range. Can you give me three concrete achievements that support it?",
    "Our team has people with {experience}+ years who earn less. How do you respond to that?",
    "Let me be direct — if we pay you that, we're compressing the pay of senior colleagues. How do you address that?",
    "What if we offer 10% below what you're asking? Is there any flexibility on your end?",
    "Interesting position. But you haven't mentioned your most recent performance metrics. What were they?",
    "We appreciate your skills in {skills}, but frankly the market rate is lower. Can you justify the premium?",
    "Let's say we agree to your number. What specific deliverables are you committing to in the first 90 days?",
]

FREELANCE_RESPONSES = [
    "That rate is way above market. Other freelancers with {skills} are quoting half that. Why should I choose you?",
    "I've been burned by freelancers before. What guarantee do you offer that this gets done right?",
    "Can you do this for a fixed price instead? Hourly rates make me nervous.",
    "My previous vendor charged much less. You'll need to convince me why you're worth the premium.",
    "What if I give you a smaller test project first — at a discounted rate — to prove your quality?",
    "I have three other quotes on my desk. What's your best number?",
    "I like your portfolio but {experience} years isn't enough to command that rate. What's your rationale?",
    "We have an internal team that could do this. Why should I pay you instead of training them?",
    "Can you break down exactly where every dollar of that budget goes?",
    "If you miss the deadline, what's the penalty? I need skin in the game from you.",
]

VENDOR_RESPONSES = [
    "We're a volume buyer. That price needs to drop by at least 20% or we go elsewhere.",
    "Your competitor just quoted us {experience}% lower for the same spec. Can you match it?",
    "I need net-60 payment terms AND a price reduction. Which can you give me today?",
    "We've been a loyal customer for years. Where's our loyalty discount?",
    "If you can't reduce cost, can you add value — extended warranty, faster delivery, priority support?",
    "Your lead times are already frustrating us. Charging more on top of that is unacceptable.",
    "We're evaluating three vendors this quarter. Price is the deciding factor. What's your final offer?",
    "What's the minimum order to unlock your best tier pricing?",
    "I have board approval to switch suppliers if costs don't come down 15% this quarter. Help me help you.",
    "We process over {experience}0 orders a year with you. Surely there's a volume deal to be had.",
]

PRESSURE_ESCALATION = [
    "I need a decision by end of day. Can you commit?",
    "This isn't negotiable — take it or leave it.",
    "I've given you more time than any other candidate/vendor/client. This is my final offer.",
    "Our CFO just approved a budget cut. The number I gave you is the ceiling.",
    "I respect your position, but we have other options and they're looking very attractive right now.",
]

def pick_response(scenario: str, profile: dict, history: list, user_msg: str) -> str:
    msg_lower = user_msg.lower()
    exp = profile.get("experience", 2)
    skills = profile.get("skills", "various skills")
    turn = len(history)

    # Detect concession signals
    concession_words = ["okay", "fine", "alright", "i can lower", "i'll accept", "how about", "maybe", "flexible", "willing"]
    made_concession = any(w in msg_lower for w in concession_words)

    # Detect strong anchoring
    anchor_words = ["because", "my value", "i bring", "i've delivered", "proven", "track record", "roi", "results"]
    strong_anchor = any(w in msg_lower for w in anchor_words)

    if scenario == "Salary Negotiation":
        pool = SALARY_RESPONSES
    elif scenario == "Freelance Client":
        pool = FREELANCE_RESPONSES
    else:
        pool = VENDOR_RESPONSES

    # Escalate pressure after turn 4
    if turn >= 4 and random.random() < 0.35:
        base = random.choice(PRESSURE_ESCALATION)
    else:
        base = random.choice(pool)

    # Personalise placeholders
    base = base.replace("{experience}", str(exp))
    base = base.replace("{skills}", skills.split(",")[0].strip() if "," in skills else skills[:20])

    # Tailor reaction
    if made_concession and turn < 3:
        base += " You moved very quickly — are you sure that's your best offer? I feel like there's more room."
    elif strong_anchor:
        base += " That's a reasonable point. But I still need you to convince the rest of the team. Can you put that in writing?"

    return base

# ══════════════════════════════════════════════════════════════════════════════
#  FEEDBACK ENGINE
# ══════════════════════════════════════════════════════════════════════════════
def analyse_conversation(conversation: list, profile: dict, scenario: str) -> dict:
    user_messages = [m["message"] for m in conversation if m["role"] == "user"]
    full_text = " ".join(user_messages).lower()
    turns = len(user_messages)

    # ── Confidence score ─────────────────────────
    confidence = 5
    confident_words = ["i believe","i'm confident","i know","my value","i've proven","absolutely","certainly","demonstrated","results","roi"]
    weak_words = ["maybe","perhaps","i think","i guess","sorry","just","only","hopefully","would it be possible","not sure"]

    for w in confident_words:
        if w in full_text:
            confidence = min(10, confidence + 1)
    for w in weak_words:
        if w in full_text:
            confidence = max(1, confidence - 1)

    # Early concession check
    early_concession = False
    if turns >= 2:
        first_two = " ".join(user_messages[:2]).lower()
        if any(w in first_two for w in ["okay","fine","i can lower","i'll accept","flexible"]):
            early_concession = True
            confidence = max(1, confidence - 2)

    # Anchoring check
    anchor_keywords = ["because","track record","delivered","roi","revenue","saved","improved","increased","percentage"]
    anchored = sum(1 for w in anchor_keywords if w in full_text)
    anchoring_score = min(10, anchored * 2)

    # Justification check
    justification_words = ["market rate","industry average","research","data","comparable","benchmark","survey"]
    justified = any(w in full_text for w in justification_words)

    # Questions asked back
    questions_asked = full_text.count("?")

    # ── Strength ─────────────────────────────────
    total = confidence + anchoring_score
    if total >= 14:
        strength = "Strong"
    elif total >= 8:
        strength = "Medium"
    else:
        strength = "Weak"

    # ── Feedback bullets ─────────────────────────
    feedback_items = []

    if early_concession:
        feedback_items.append(("warn", "⚠️ Early concession detected — you softened your position in the first 2 exchanges. Hold your anchor longer."))
    if anchoring_score < 4:
        feedback_items.append(("warn", "⚠️ Weak anchoring — you didn't substantiate your position with enough evidence or data."))
    if not justified:
        feedback_items.append(("warn", "⚠️ Missing market justification — citing industry benchmarks or salary surveys strengthens your stance."))
    if questions_asked == 0:
        feedback_items.append(("tip", "💡 You never asked a question. Great negotiators probe the other side's constraints — ask WHY, not just beg for YES."))
    if confidence <= 4:
        feedback_items.append(("warn", "⚠️ Low confidence language detected (maybe, perhaps, just, sorry). Replace with assertive framing."))
    if "value" not in full_text and "bring" not in full_text:
        feedback_items.append(("tip", "💡 Never mentioned your value proposition. Always anchor to what you bring, not just what you want."))
    if confidence >= 8:
        feedback_items.append(("good", "✅ Strong confident language throughout — you maintained a firm position."))
    if anchoring_score >= 6:
        feedback_items.append(("good", "✅ Good use of evidence and justification to support your ask."))
    if questions_asked >= 2:
        feedback_items.append(("good", "✅ You used questions effectively to understand the other side's position."))
    if not early_concession and turns >= 3:
        feedback_items.append(("good", "✅ You held your ground across multiple turns — that's disciplined negotiating."))

    # ── Tips for next time ───────────────────────
    tips = {
        "Salary Negotiation": "Next time, open with a specific number backed by market data. Use 'Based on [source], the range is X–Y, and given my experience, I'm targeting Z.'",
        "Freelance Client": "Lead with outcomes, not hours. Clients pay for results. Frame your rate as 'you'll get X result — here's what that's worth.'",
        "Vendor Negotiation": "Bundle concessions. If they want lower price, ask for something in return — longer contract, faster payment, exclusivity.",
    }

    return {
        "confidence": confidence,
        "anchoring": anchoring_score,
        "strength": strength,
        "items": feedback_items if feedback_items else [("good", "✅ Solid initial attempt. Keep practicing to sharpen your edge.")],
        "scenario_tip": tips.get(scenario, ""),
    }

# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT
# ══════════════════════════════════════════════════════════════════════════════
def generate_conversation_text(conversation, feedback, profile, scenario) -> str:
    lines = []
    lines.append("=" * 60)
    lines.append("  NegotioAI – Negotiation Practice Session")
    lines.append(f"  Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append("=" * 60)
    lines.append(f"\nSCENARIO: {scenario}")
    if profile:
        lines.append(f"PROFILE : {profile.get('role','—')} | {profile.get('experience','—')} yrs | {profile.get('skills','—')}")
    lines.append("\n" + "-" * 60)
    lines.append("CONVERSATION TRANSCRIPT")
    lines.append("-" * 60)
    for i, msg in enumerate(conversation, 1):
        speaker = "YOU         " if msg["role"] == "user" else "NEGOTIATOR  "
        lines.append(f"\n[{i:02d}] {speaker}: {msg['message']}")
    if feedback:
        lines.append("\n" + "=" * 60)
        lines.append("PERFORMANCE FEEDBACK")
        lines.append("=" * 60)
        lines.append(f"\n  Confidence Score    : {feedback['confidence']} / 10")
        lines.append(f"  Anchoring Score     : {feedback['anchoring']} / 10")
        lines.append(f"  Negotiation Strength: {feedback['strength']}")
        lines.append("\nDETAILED FEEDBACK:")
        for kind, text in feedback["items"]:
            lines.append(f"  • {text}")
        if feedback.get("scenario_tip"):
            lines.append(f"\nPRO TIP:\n  {feedback['scenario_tip']}")
    lines.append("\n" + "=" * 60)
    lines.append("  Practice more at NegotioAI")
    lines.append("=" * 60)
    return "\n".join(lines)

# ══════════════════════════════════════════════════════════════════════════════
#  SIDEBAR  — Profile Setup
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown('<div class="section-label">Your Profile</div>', unsafe_allow_html=True)

    input_mode = st.radio("Input method", ["Manual Entry", "Upload Resume"], label_visibility="collapsed", horizontal=True)

    profile_data = {}

    if input_mode == "Upload Resume":
        uploaded = st.file_uploader("Resume (PDF or DOCX)", type=["pdf","docx"])
        if uploaded:
            raw = uploaded.read()
            if uploaded.name.endswith(".pdf"):
                text = extract_pdf_text(raw)
            else:
                text = extract_docx_text(raw)
            if text.strip():
                parsed = parse_profile_from_text(text)
                st.success("✅ Resume parsed")
                profile_data = parsed
                # Let user override
                profile_data["role"] = st.text_input("Target Role", value=parsed["role"])
                profile_data["experience"] = st.number_input("Years of Experience", min_value=0, max_value=50, value=parsed["experience"])
                profile_data["skills"] = st.text_area("Key Skills (auto-detected)", value=parsed["skills"], height=80)
            else:
                st.warning("Could not read resume text. Switch to Manual Entry.")
        else:
            st.info("📎 Upload your resume to auto-fill your profile.")
    else:
        profile_data["role"] = st.text_input("Target Role", placeholder="e.g. Senior Data Scientist")
        profile_data["experience"] = st.number_input("Years of Experience", min_value=0, max_value=50, value=3)
        profile_data["skills"] = st.text_area("Key Skills", placeholder="e.g. Python, SQL, leadership", height=80)

    if st.button("✅ Save Profile", use_container_width=True):
        if profile_data.get("role","").strip() and profile_data.get("skills","").strip():
            st.session_state.user_profile = profile_data
            st.session_state.profile_set = True
            st.success("Profile saved!")
        else:
            st.error("Please fill in Role and Skills.")

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # Scenario
    st.markdown('<div class="section-label">Scenario</div>', unsafe_allow_html=True)
    scenario_options = {
        "💼 Salary Negotiation": "Salary Negotiation",
        "🤝 Freelance Client": "Freelance Client",
        "📦 Vendor Negotiation": "Vendor Negotiation",
    }
    scenario_label = st.selectbox("Choose scenario", list(scenario_options.keys()), label_visibility="collapsed")
    new_scenario = scenario_options[scenario_label]
    if new_scenario != st.session_state.scenario:
        st.session_state.scenario = new_scenario
        st.session_state.conversation = []
        st.session_state.feedback = None
        st.session_state.turn_count = 0

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # Reset
    if st.button("🔄 Reset Conversation", use_container_width=True):
        st.session_state.conversation = []
        st.session_state.feedback = None
        st.session_state.turn_count = 0
        st.rerun()

    # Info
    st.markdown("""
    <div style="font-size:0.75rem; color:#6b7280; margin-top:1rem; line-height:1.6;">
    <b style="color:#e8c84a;">How to use:</b><br>
    1. Set your profile<br>
    2. Pick a scenario<br>
    3. Start negotiating<br>
    4. Get feedback after 3+ turns<br>
    5. Download your session
    </div>
    """, unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
#  MAIN AREA
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<div class="nego-header">
  <h1>💬 NegotioAI</h1>
  <p>Personalized Negotiation Coach · Practice · Get Feedback · Improve</p>
</div>
""", unsafe_allow_html=True)

profile = st.session_state.user_profile
scenario = st.session_state.scenario
conversation = st.session_state.conversation

# ── Profile & scenario status bar ────────────────────────────────────────────
col_p, col_s = st.columns([3, 2])
with col_p:
    if profile:
        st.markdown(f"""
        <div class="profile-badge">
          <span class="profile-icon">👤</span>
          <div class="profile-info">
            <strong>{profile.get('role','—')}</strong><br>
            <small>{profile.get('experience','?')} yrs · {profile.get('skills','—')[:50]}{'…' if len(profile.get('skills','')) > 50 else ''}</small>
          </div>
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown('<div class="warn-box">⚠️ No profile set — go to the sidebar to enter your details before negotiating.</div>', unsafe_allow_html=True)

with col_s:
    icons = {"Salary Negotiation":"💼","Freelance Client":"🤝","Vendor Negotiation":"📦"}
    st.markdown(f"""
    <div style="height:100%; display:flex; flex-direction:column; justify-content:center;">
      <div class="scenario-chip">{icons.get(scenario,'🎯')} {scenario}</div>
      <div class="turn-badge">{len(conversation) // 2} turn(s) completed</div>
    </div>
    """, unsafe_allow_html=True)

# ── Tip ───────────────────────────────────────────────────────────────────────
if not conversation:
    scenario_openers = {
        "Salary Negotiation": "\"I'd like to discuss the compensation package for this role — based on my research and experience, I'm targeting $___. Here's why...\"",
        "Freelance Client": "\"Thanks for reaching out. For a project of this scope, my rate is $___ per hour / $___K fixed. Let me explain the value...\"",
        "Vendor Negotiation": "\"We appreciate the partnership. To continue at this volume, we need to revisit pricing — specifically, a __% reduction...\"",
    }
    st.markdown(f"""
    <div class="tip-box">
    💡 <b>Suggested opening:</b> {scenario_openers.get(scenario,'')}
    </div>
    """, unsafe_allow_html=True)

# ── Chat display ──────────────────────────────────────────────────────────────
for msg in conversation:
    with st.chat_message(msg["role"], avatar="🧑" if msg["role"] == "user" else "🤖"):
        st.markdown(msg["message"])

# ── Chat input ────────────────────────────────────────────────────────────────
user_input = st.chat_input("Type your negotiation move…", disabled=(profile is None))

if user_input:
    user_input = user_input.strip()
    if not user_input:
        st.warning("Please type something.")
    elif not profile:
        st.error("Set your profile in the sidebar first.")
    else:
        # Append user message
        st.session_state.conversation.append({"role": "user", "message": user_input})

        # Generate AI response
        ai_reply = pick_response(scenario, profile, st.session_state.conversation, user_input)
        st.session_state.conversation.append({"role": "assistant", "message": ai_reply})
        st.session_state.turn_count += 1

        # Auto-generate feedback after 3+ user turns
        user_turns = sum(1 for m in st.session_state.conversation if m["role"] == "user")
        if user_turns >= 3:
            st.session_state.feedback = analyse_conversation(
                st.session_state.conversation, profile, scenario
            )

        st.rerun()

# ── Feedback panel ────────────────────────────────────────────────────────────
if st.session_state.feedback:
    fb = st.session_state.feedback
    conf = fb["confidence"]
    anch = fb["anchoring"]
    strength = fb["strength"]
    strength_class = f"strength-{strength.lower()}"

    st.markdown("---")
    st.markdown("""
    <div class="feedback-title">📊 Live Performance Feedback</div>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown(f"""
        <div class="score-row">
          <span class="score-label">Confidence</span>
          <span class="score-value" style="color:{'#4ade80' if conf>=7 else '#e8c84a' if conf>=5 else '#ff5a5a'}">{conf} / 10</span>
        </div>
        """, unsafe_allow_html=True)
    with col2:
        st.markdown(f"""
        <div class="score-row">
          <span class="score-label">Anchoring</span>
          <span class="score-value" style="color:{'#4ade80' if anch>=6 else '#e8c84a' if anch>=4 else '#ff5a5a'}">{anch} / 10</span>
        </div>
        """, unsafe_allow_html=True)
    with col3:
        st.markdown(f"""
        <div class="score-row">
          <span class="score-label">Overall Strength</span>
          <span class="score-value {strength_class}">{strength}</span>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    for kind, text in fb["items"]:
        st.markdown(f'<div class="feedback-item {kind}">{text}</div>', unsafe_allow_html=True)

    if fb.get("scenario_tip"):
        st.markdown(f"""
        <div class="feedback-item tip" style="margin-top:0.8rem;">
        🎯 <b>Pro Tip:</b> {fb['scenario_tip']}
        </div>
        """, unsafe_allow_html=True)

    # Download button
    st.markdown("<br>", unsafe_allow_html=True)
    export_text = generate_conversation_text(conversation, fb, profile, scenario)
    st.download_button(
        label="📄 Download Full Session Report",
        data=export_text,
        file_name=f"negotioai_session_{datetime.now().strftime('%Y%m%d_%H%M')}.txt",
        mime="text/plain",
        use_container_width=True,
    )
elif len(conversation) > 0:
    turns_left = 3 - sum(1 for m in conversation if m["role"] == "user")
    if turns_left > 0:
        st.markdown(f"""
        <div style="text-align:center; color:#6b7280; font-size:0.82rem; margin-top:1rem;">
        🔄 Feedback unlocks after {turns_left} more turn(s)…
        </div>
        """, unsafe_allow_html=True)
