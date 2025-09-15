import streamlit as st
import os
import json
import requests
from datetime import datetime
import re
from pathlib import Path

# -----------------------
# Configuration
# -----------------------
st.set_page_config(page_title="AI Excel Mock Interviewer", layout="centered")
TRANSCRIPTS_DIR = Path("transcripts")
TRANSCRIPTS_DIR.mkdir(exist_ok=True)

# Load Perplexity key from ENV or Streamlit secrets
PERPLEXITY_API_KEY = os.getenv("PERPLEXITY_API_KEY") or st.secrets.get("PERPLEXITY_API_KEY", None)
if not PERPLEXITY_API_KEY:
    st.warning("Perplexity API key not found. Set env var PERPLEXITY_API_KEY or add to Streamlit secrets.")

# -----------------------
# Helper functions
# -----------------------
def now_str():
    return datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")

def save_transcript(data):
    filename = TRANSCRIPTS_DIR / f"transcript_{now_str()}.json"
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    return filename

def call_llm_evaluate(prompt, max_tokens=250):
    """
    Call Perplexity Chat Completion (using llama-2-70b-chat by default).
    Returns the assistant text or raises exception.
    """
    if not PERPLEXITY_API_KEY:
        raise RuntimeError("Perplexity API key not configured.")
    try:
        url = "https://api.perplexity.ai/chat/completions"
        headers = {
            "Authorization": f"Bearer {PERPLEXITY_API_KEY}",
            "Content-Type": "application/json"
        }
        data = {
            "model": "llama-2-70b-chat",  # You can also try mistral-7b-instruct
            "messages": [
                {"role": "system", "content": "You are an objective Excel interviewer assistant that evaluates candidate answers concisely."},
                {"role": "user", "content": prompt}
            ],
            "max_tokens": max_tokens,
            "temperature": 0.0
        }
        response = requests.post(url, headers=headers, json=data)
        response.raise_for_status()
        resp_json = response.json()
        return resp_json["choices"][0]["message"]["content"].strip()
    except Exception as e:
        raise e

def llm_generate_question(topic_instruction):
    """
    Use LLM (Perplexity) to create a concise question on a specific Excel topic.
    """
    prompt = (
        "Generate a single, clear Excel interview question for a candidate. "
        "Keep it short (one or two sentences). Topic instruction: "
        f"{topic_instruction}\n\n"
        "Return only the question text."
    )
    return call_llm_evaluate(prompt, max_tokens=80)

def sanitize_text(s: str):
    return re.sub(r"\s+", " ", s).strip()

# Simple rule checks for formula-based answers
FORMULA_KEYWORDS = {
    "VLOOKUP": ["VLOOKUP"],
    "INDEX_MATCH": ["INDEX(", "MATCH("],
    "SUMIFS": ["SUMIFS("],
    "PIVOT_TABLE": ["PIVOT TABLE", "PIVOT TABLES", "PIVOT"],
    "XLOOKUP": ["XLOOKUP("],
    "FILTER": ["FILTER("]
}

def formula_rule_check(answer_text, expected_keywords):
    """
    Returns score 1 or 0 and a short reason.
    expected_keywords: list of keywords to check presence for (case-insensitive)
    """
    ans_up = answer_text.upper()
    for kw in expected_keywords:
        if kw.upper() in ans_up:
            return 1, f"Found keyword `{kw}` in answer."
    return 0, f"Expected keyword(s) {expected_keywords} not found."

def evaluate_answer(question_obj, answer_text):
    """
    Hybrid evaluation:
     - If q_type == 'formula', apply rule-based check + fallback to LLM if ambiguous.
     - If q_type == 'concept', ask LLM to score 0..1 and provide reason+suggestion.
    Returns: dict {score, reason, suggestion}
    """
    q_type = question_obj.get("type")
    expected = question_obj.get("expected_keywords", [])
    answer_text = sanitize_text(answer_text or "")

    if q_type == "formula":
        score, reason = formula_rule_check(answer_text, expected)
        suggestion = ""
        if score == 0:
            # Ask LLM for brief feedback
            prompt = (
                f"Candidate answered: \"{answer_text}\" for the formula question: \"{question_obj['text']}\".\n"
                f"Expected to include or mention: {expected}.\n"
                "Give a short evaluation: returns JSON with fields: score (0 or 1), reason (one sentence), suggestion (one sentence).\n"
                "Be concise."
            )
            try:
                llm_resp = call_llm_evaluate(prompt)
                # Attempt to parse JSON-like output; fallback to plain text
                # We'll try to extract numbers and sentences.
                # If LLM returns JSON, load it; else put it in suggestion.
                try:
                    parsed = json.loads(llm_resp)
                    return {
                        "score": int(parsed.get("score", score)),
                        "reason": parsed.get("reason", reason),
                        "suggestion": parsed.get("suggestion", "")
                    }
                except Exception:
                    suggestion = llm_resp
            except Exception as e:
                suggestion = f"LLM unavailable: {e}"
        return {"score": score, "reason": reason, "suggestion": suggestion}

    else:  # conceptual / scenario
        prompt = (
            f"You are an objective evaluator. Evaluate the candidate's answer for this interview question.\n\n"
            f"Question: {question_obj['text']}\n"
            f"Expected key points: {question_obj.get('expected_points', 'No specific expectations provided')}\n"
            f"Candidate answer: {answer_text}\n\n"
            "Return a JSON object with fields:\n"
            "- score: a number between 0 and 1 (can be 0, 0.5, or 1)\n"
            "- reason: one-sentence explanation of the score\n"
            "- suggestion: one-sentence actionable improvement\n\n"
            "Return only the JSON."
        )
        try:
            llm_resp = call_llm_evaluate(prompt)
            try:
                parsed = json.loads(llm_resp)
                # normalize
                sc = parsed.get("score", 0)
                return {
                    "score": float(sc),
                    "reason": parsed.get("reason", ""),
                    "suggestion": parsed.get("suggestion", "")
                }
            except Exception:
                # If not strict JSON, do a softer parse fallback:
                return {"score": 0.5, "reason": "Could not parse evaluator output", "suggestion": llm_resp}
        except Exception as e:
            return {"score": 0.0, "reason": f"LLM error: {e}", "suggestion": ""}

# -----------------------
# Default questions
# -----------------------
DEFAULT_QUESTIONS = [
    {"type": "formula", "text": "Write a VLOOKUP formula to return the price of a product where the ProductID is in column A and price is in column C.", "expected_keywords": ["VLOOKUP("]},
    {"type": "concept", "text": "Explain the difference between absolute and relative cell references in Excel.", "expected_points": ["$A$1", "A1", "copying formulas behaviour"]},
    {"type": "scenario", "text": "How would you create a Pivot Table to show total sales by region and product?", "expected_points": ["Insert PivotTable", "Rows: Region", "Values: Sales", "Drag fields"]},
    {"type": "formula", "text": "How would you use SUMIFS to total sales for 'North' region where column B is Region and column C is Sales?", "expected_keywords": ["SUMIFS("]},
    {"type": "concept", "text": "When would you use INDEX+MATCH instead of VLOOKUP?", "expected_points": ["left lookup", "performance", "column order independence"]}
]

# -----------------------
# Streamlit UI & Flow
# -----------------------
if "stage" not in st.session_state:
    st.session_state.stage = "intro"
    st.session_state.questions = DEFAULT_QUESTIONS.copy()
    st.session_state.q_index = 0
    st.session_state.transcript = []  # list of dicts {q, answer, eval}
    st.session_state.generated_questions = []

st.title("🧾 AI-Powered Excel Mock Interviewer (Simple PoC)")
st.write("A minimal mock-interviewer that uses generative AI for question phrasing and evaluation. Keep answers short and to the point.")

# Sidebar for settings
with st.sidebar.expander("Settings & Options", expanded=False):
    st.write("Model & basic config")
    st.write("Uses `gpt-3.5-turbo` for evaluations (works broadly).")
    regen = st.checkbox("Allow regenerating questions via LLM", value=False)
    save_local = st.checkbox("Save transcripts locally", value=True)
    st.write("---")
    st.write("OpenAI key status:")
    if PERPLEXITY_API_KEY:
        st.success("OpenAI key configured")
    else:
        st.error("No OpenAI key: set OPENAI_API_KEY env var or add to Streamlit secrets.")

# Intro stage
if st.session_state.stage == "intro":
    st.header("Welcome!")
    st.write(
        "This simple AI interviewer will ask 5 Excel questions (mix of formula and conceptual). "
        "You can answer in the text box. The system evaluates each answer and gives feedback at the end."
    )
    name = st.text_input("Candidate name (optional)", key="candidate_name")
    cols = st.columns([1,1,1])
    if cols[1].button("Start Interview"):
        st.session_state.stage = "asking"
        st.session_state.q_index = 0
        # Optional: if regen enabled, generate variants
        if regen and PERPLEXITY_API_KEY:
            st.session_state.generated_questions = []
            for q in st.session_state.questions:
                try:
                    instr = q["text"]
                    gen = llm_generate_question(instr)
                    st.session_state.generated_questions.append(gen)
                except Exception:
                    st.session_state.generated_questions.append(q["text"])
        st.rerun()

# Asking stage
elif st.session_state.stage == "asking":
    q_idx = st.session_state.q_index
    if q_idx >= len(st.session_state.questions):
        st.session_state.stage = "summary"
        st.rerun()

    q_obj = st.session_state.questions[q_idx]
    display_qtext = st.session_state.generated_questions[q_idx] if st.session_state.generated_questions else q_obj["text"]
    st.subheader(f"Question {q_idx+1} of {len(st.session_state.questions)}")
    st.write(f"**{display_qtext}**")
    answer = st.text_area("Your answer (type formula or explanation):", height=140, key=f"answer_{q_idx}")

    col1, col2, col3 = st.columns([1,1,1])
    if col3.button("Submit answer"):
        # Evaluate
        with st.spinner("Evaluating..."):
            try:
                eval_result = evaluate_answer(q_obj, answer)
            except Exception as e:
                eval_result = {"score": 0, "reason": f"Evaluation error: {e}", "suggestion": ""}
            record = {
                "question_index": q_idx,
                "question": display_qtext,
                "raw_question_obj": q_obj,
                "answer": answer,
                "evaluation": eval_result,
                "timestamp": datetime.utcnow().isoformat()+"Z"
            }
            st.session_state.transcript.append(record)
            st.session_state.q_index += 1
            st.success(f"Recorded. Score: {eval_result.get('score')}")
            st.rerun()

    if col2.button("Skip question"):
        st.session_state.transcript.append({
            "question_index": q_idx,
            "question": display_qtext,
            "raw_question_obj": q_obj,
            "answer": "",
            "evaluation": {"score": 0, "reason": "Skipped", "suggestion": "Attempt the question next time."},
            "timestamp": datetime.utcnow().isoformat()+"Z"
        })
        st.session_state.q_index += 1
        st.rerun()

    if col1.button("Cancel interview"):
        st.session_state.stage = "intro"
        st.session_state.transcript = []
        st.session_state.q_index = 0
        st.rerun()

# Summary stage
elif st.session_state.stage == "summary":
    st.header("Interview Complete ✅")
    candidate_name = st.session_state.get("candidate_name", "").strip() or "Unknown"
    st.write(f"Candidate: **{candidate_name}**")
    # Compute score
    total_possible = len(st.session_state.questions)
    # For conceptual questions scores may be fractional
    score_sum = 0.0
    for r in st.session_state.transcript:
        sc = r["evaluation"].get("score", 0)
        try:
            score_sum += float(sc)
        except:
            score_sum += 0.0
    st.write(f"Total score: **{score_sum:.2f} / {total_possible}**")

    st.subheader("Transcript & Evaluations")
    for r in st.session_state.transcript:
        st.markdown(f"**Q:** {r['question']}")
        st.markdown(f"**A:** {r['answer'] or '*<no answer>*'}")
        ev = r["evaluation"]
        st.markdown(f"- **Score:** {ev.get('score')}  \n- **Reason:** {ev.get('reason')}  \n- **Suggestion:** {ev.get('suggestion')}")
        st.write("---")

    # Auto-generate final feedback summary using LLM
    st.subheader("AI Feedback Summary")
    try:
        # Create compact summary of Q/A
        qa_summary = "\n".join(
            [f"Q: {r['question']} || A: {r['answer'] or '<no answer>'} || Score: {r['evaluation'].get('score')}" for r in st.session_state.transcript]
        )
        prompt = (
            "You are an HR technical interviewer assistant. Based on the following short interview transcript "
            "with question/answer and per-question scores, produce a concise feedback report. Include:\n"
            "- short overall assessment (Beginner/Intermediate/Advanced)\n"
            "- 3 strengths\n"
            "- 3 areas to improve\n"
            "- suggested next steps to practice Excel (2-3 bullet points)\n\n"
            f"Transcript:\n{qa_summary}\n\n"
            "Return the feedback as plain text."
        )
        llm_feedback = call_llm_evaluate(prompt, max_tokens=300)
        st.text_area("AI-generated feedback", value=llm_feedback, height=220)
    except Exception as e:
        st.error(f"Could not generate final feedback via LLM: {e}")

    # Save & download options
    if save_local:
        saved_file = save_transcript({
            "candidate_name": candidate_name,
            "timestamp": datetime.utcnow().isoformat()+"Z",
            "transcript": st.session_state.transcript,
            "score_total": score_sum,
            "num_questions": total_possible
        })
        st.success(f"Transcript saved to: {saved_file}")

    # Download JSON
    if st.button("Download transcript JSON"):
        data = {
            "candidate_name": candidate_name,
            "timestamp": datetime.utcnow().isoformat()+"Z",
            "transcript": st.session_state.transcript,
            "score_total": score_sum,
            "num_questions": total_possible,
            "generated_feedback": llm_feedback if 'llm_feedback' in locals() else ""
        }
        st.download_button("Download JSON", json.dumps(data, indent=2, ensure_ascii=False), file_name=f"transcript_{now_str()}.json", mime="application/json")

    # Download plain text
    if st.button("Download transcript as TXT"):
        txt_lines = []
        txt_lines.append(f"Candidate: {candidate_name}")
        txt_lines.append(f"Timestamp: {datetime.utcnow().isoformat()}Z")
        txt_lines.append(f"Score: {score_sum:.2f} / {total_possible}")
        txt_lines.append("\nTranscript:")
        for r in st.session_state.transcript:
            txt_lines.append(f"Q: {r['question']}")
            txt_lines.append(f"A: {r['answer'] or '<no answer>'}")
            txt_lines.append(f"Eval: score={r['evaluation'].get('score')} reason={r['evaluation'].get('reason')}")
            txt_lines.append("-"*30)
        txt_lines.append("\nAI Feedback:\n")
        txt_lines.append(llm_feedback if 'llm_feedback' in locals() else "")
        txt_content = "\n".join(txt_lines)
        st.download_button("Download TXT", txt_content, file_name=f"transcript_{now_str()}.txt", mime="text/plain")

    # Reset interview
    if st.button("Start a new interview"):
        st.session_state.stage = "intro"
        st.session_state.transcript = []
        st.session_state.q_index = 0
        st.rerun()
