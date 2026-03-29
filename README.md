# 💬 NegotioAI – Personalized Negotiation Coach

A **demo-ready hackathon project** that lets users practice real-world negotiation scenarios against a rule-based AI counterpart — with live scoring, feedback, and session export.

---

## 🚀 Quick Start

```bash
# 1. Install dependencies
pip install streamlit PyPDF2 python-docx

# 2. Run
streamlit run app.py
```

App opens at **http://localhost:8501**

---

## 🧠 Features

| Feature | Details |
|---|---|
| **User Profile** | Manual entry OR resume upload (PDF/DOCX auto-parsed) |
| **3 Scenarios** | Salary Negotiation · Freelance Client · Vendor Negotiation |
| **AI Negotiator** | Rule-based, context-aware pushback that escalates pressure |
| **Live Feedback** | Confidence score, Anchoring score, Strength rating after 3+ turns |
| **Detailed Notes** | Detects early concessions, weak anchoring, missing justification |
| **Export** | Full transcript + feedback as downloadable `.txt` |
| **Clean UI** | Dark theme, Syne + DM Sans, responsive layout |

---

## 📁 File Structure

```
negotioai/
└── app.py        # Complete single-file Streamlit app
└── README.md     # This file
```

---

## 🎯 How to Demo

1. Open sidebar → enter **role, years of experience, skills** → click **Save Profile**
2. Choose a **scenario** from the dropdown
3. Type your opening negotiation move in the chat box
4. AI pushes back — keep negotiating for 3+ turns
5. **Feedback panel** appears automatically with scores
6. Click **Download Full Session Report** to export

---

## 🔬 Tech Stack

- **Streamlit** — UI framework
- **PyPDF2** — PDF text extraction
- **python-docx** — DOCX text extraction
- **Rule-based NLP** — keyword/pattern matching for AI responses and feedback
- **Zero external APIs** — fully self-contained

---

## 📊 Feedback Dimensions

| Metric | Measures |
|---|---|
| **Confidence (1–10)** | Use of assertive vs hedging language |
| **Anchoring (1–10)** | Evidence, data, and value-based justification |
| **Strength** | Weak / Medium / Strong composite |

Specific flags detected:
- ⚠️ Early concession (caving in first 2 turns)
- ⚠️ Weak anchoring (no evidence cited)
- ⚠️ Missing market justification
- ⚠️ Low confidence language
- 💡 Not asking questions back
- ✅ Positive patterns recognized too

---

## 🏆 Hackathon Pitch

> **NegotioAI** transforms negotiation practice from uncomfortable role-play with a colleague into a private, judgment-free simulation. The AI applies real pressure — challenging your experience, questioning your rate, and escalating tactics — so you can walk into any negotiation rehearsed and confident.
