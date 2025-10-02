# Tiny-Input → Full Study Guide (CLI)
# - No web server. Run in terminal:  python study_guide_cli.py
# - Uses the same model & URL style as your other app (solar-pro2).

import os
import re
import json
import datetime
from typing import Any, Dict, List, Optional

import requests
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt, Inches

# ---------- ENV / CONFIG ----------
load_dotenv()  # read .env in current working dir
UPSTAGE_API_KEY = os.getenv("UPSTAGE_API_KEY", "")
MODEL = "solar-pro2"
UPSTAGE_CHAT_COMPLETIONS_URL = "https://api.upstage.ai/v1/chat/completions"

if not UPSTAGE_API_KEY:
    raise SystemExit("❌ Please set UPSTAGE_API_KEY in your .env")

# ---------- PROMPTS ----------
SYSTEM_PROMPT = """You are a precise CFA Level I study coach. Write structured, exam-aligned guides.
Style: clear, step-by-step, symbols inline, minimal fluff.
Show formulas both symbolically and in calculator-ready forms.
Units: annual unless stated. Show where assumptions matter.
When asked for quizzes, include answer keys and brief rationales.
"""

USER_TMPL = """Make a CFA study guide.
Exam: {exam}
Topic: {topic}
Optional focus: {focus}
Locale: {locale}
Depth level: {level}

Output sections (markdown):
1) Overview (3–5 bullets)
2) Learning Objectives (aligned to exam verbs: define, compute, compare, interpret)
3) Key Concepts & Notation (table)
4) Formulas & Rearrangements (with variable definitions)
5) Worked Examples (easy → medium → exam-style; show steps)
6) Common Pitfalls & Tips (bullets)
7) Quick Drills (5 items, numeric; give answers after each)
8) Mastery Check (5 MCQs, increasing difficulty; include correct choice and 1–2 line explanations)
9) Glossary (10 items)

Constraints:
- Prefer precise numbers; avoid unrealistic rates.
- If focus is set, prioritize it but keep minimal surrounding context.
- Use plain markdown; no LaTeX blocks.
- Keep symbols consistent across sections.
"""

QUIZ_ONLY_TMPL = """Create 5 multiple-choice questions for:
Exam: {exam}
Topic: {topic}
Optional focus: {focus}
Locale: {locale}

For each MCQ provide:
- question text
- 4 choices labeled A–D
- correct choice (A–D)
- a 1–2 sentence explanation

Return as a JSON array of objects with keys:
["q", "choices", "answer", "explain"].
Ensure valid JSON.
"""

# ---------- Upstage SOLAR helpers ----------
def call_solar_text(messages: List[Dict[str, str]], temperature: float = 0.2, top_p: float = 0.8) -> str:
    headers = {
        "Authorization": f"Bearer {UPSTAGE_API_KEY}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": MODEL,
        "messages": messages,
        "temperature": temperature,
        "top_p": top_p,
        "stream": False,
    }
    r = requests.post(UPSTAGE_CHAT_COMPLETIONS_URL, headers=headers, data=json.dumps(payload), timeout=120)
    if r.status_code != 200:
        raise RuntimeError(f"[Upstage HTTP {r.status_code}] {r.text[:600]}")
    data = r.json()
    return data["choices"][0]["message"]["content"]

def call_solar_json(messages: List[Dict[str, str]], temperature: float = 0.1) -> Any:
    raw = call_solar_text(messages, temperature=temperature, top_p=0.0)
    txt = raw.strip()

    # Unwrap ```json fences if present
    if txt.startswith("```"):
        txt = txt.strip("`")
        txt = txt.replace("json\n", "").replace("json\r\n", "")

    # Try parse JSON
    try:
        return json.loads(txt)
    except Exception:
        # Last resort: carve out largest JSON block
        try:
            start = txt.find("[")
            end = txt.rfind("]")
            if start != -1 and end != -1 and end > start:
                return json.loads(txt[start:end+1])
            start = txt.find("{")
            end = txt.rfind("}")
            if start != -1 and end != -1 and end > start:
                return json.loads(txt[start:end+1])
        except Exception:
            pass
        raise RuntimeError("Model did not return valid JSON.")

# ---------- Docx writer ----------
def md_to_docx_lines(md: str) -> List[str]:
    """Very light markdown -> lines. Keep it simple for study notes."""
    # You could make this fancier; for now keep raw lines and add minimal formatting hints.
    lines = md.replace("\r\n", "\n").split("\n")
    return lines

def write_docx(title: str, guide_md: str, quiz: Optional[List[Dict[str, Any]]], out_path: str) -> None:
    doc = Document()

    # Title
    h1 = doc.add_heading(title, level=0)
    # Adjust title spacing a bit (optional)
    h1_run = h1.runs[0]
    h1_run.font.size = Pt(16)

    doc.add_paragraph("")  # spacer

    # Guide content
    doc.add_heading("Study Guide", level=1)
    for line in md_to_docx_lines(guide_md):
        if not line.strip():
            doc.add_paragraph("")
            continue

        # Simple markdown-ish handling
        if line.startswith("# "):
            doc.add_heading(line[2:].strip(), level=1)
        elif line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=2)
        elif line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=3)
        elif line.startswith(("- ", "* ")):
            p = doc.add_paragraph(line[2:].strip(), style="List Bullet")
        elif re.match(r"^\d+\)\s", line) or re.match(r"^\d+\.\s", line):
            # ordered-item look
            p = doc.add_paragraph(re.sub(r"^\d+[\)\.]\s", "", line).strip(), style="List Number")
        else:
            doc.add_paragraph(line)

    # Quiz (if present)
    if quiz:
        doc.add_page_break()
        doc.add_heading("Mastery Check (MCQs)", level=1)
        for idx, item in enumerate(quiz, start=1):
            q = item.get("q", "").strip()
            choices = item.get("choices", [])
            ans = item.get("answer", "").strip()
            explain = item.get("explain", "").strip()

            doc.add_paragraph(f"{idx}. {q}")
            for i, choice in enumerate(choices):
                label = chr(ord("A") + i)
                doc.add_paragraph(f"   {label}) {choice}", style="List Bullet")
            doc.add_paragraph(f"   ✅ Answer: {ans}")
            if explain:
                doc.add_paragraph(f"   Why: {explain}")
            doc.add_paragraph("")

    # Save
    doc.save(out_path)

# ---------- Core generate ----------
def generate_study_guide(exam: str, topic: str, focus: Optional[str], level: str = "standard",
                         locale: str = "en", include_quiz: bool = True) -> Dict[str, Any]:
    user_prompt = USER_TMPL.format(
        exam=exam,
        topic=topic,
        focus=focus or "none",
        locale=locale,
        level=level,
    )

    guide_md = call_solar_text(
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
        top_p=0.8,
    )

    quiz_block = None
    if include_quiz:
        quiz_prompt = QUIZ_ONLY_TMPL.format(
            exam=exam, topic=topic, focus=focus or "none", locale=locale
        )
        try:
            quiz_block = call_solar_json(
                messages=[
                    {"role": "system", "content": "You are a precise CFA tutor. Return strict JSON."},
                    {"role": "user", "content": quiz_prompt},
                ],
                temperature=0.1,
            )
            if not isinstance(quiz_block, list):
                quiz_block = None
        except Exception:
            quiz_block = None

    title = f"{exam} · {topic}" + (f" — Focus: {focus}" if focus else "")
    return {"title": title, "markdown": guide_md, "quiz": quiz_block}

# ---------- CLI ----------
def safe_filename(s: str) -> str:
    s = re.sub(r"[^\w\-. ]", "_", s)
    return re.sub(r"\s+", "_", s).strip("_")

def main():
    print("=== Study Guide Generator (Upstage SOLAR: solar-pro2) ===\n")

    # Gather inputs
    exam = input("Exam (e.g., CFA Level I): ").strip() or "CFA Level I"
    topic = input("Topic (e.g., Time Value of Money in Finance): ").strip()
    focus = input("Optional focus (e.g., Annuity) [press Enter to skip]: ").strip()
    level = (input("Depth level [concise | standard | deep] (default: standard): ").strip() or "standard").lower()
    locale = (input("Locale [en | ko] (default: en): ").strip() or "en").lower()
    include_quiz_in = (input("Include quiz? [y/N]: ").strip().lower() or "n")
    include_quiz = include_quiz_in in ("y", "yes")

    if not topic:
        print("Topic is required. Exiting.")
        return

    print("\nGenerating…\n")
    try:
        result = generate_study_guide(exam, topic, focus or None, level=level, locale=locale, include_quiz=include_quiz)
    except Exception as e:
        print(f"❌ Error: {e}")
        return

    title = result["title"]
    guide_md = result["markdown"]
    quiz = result.get("quiz")

    # Print to terminal
    print(f"=== {title} ===\n")
    print(guide_md)
    if quiz:
        print("\n--- Mastery Check (MCQs) ---")
        for i, q in enumerate(quiz, 1):
            print(f"\n{i}. {q.get('q','')}")
            choices = q.get("choices", [])
            for j, c in enumerate(choices):
                print(f"   {chr(ord('A')+j)}) {c}")
            print(f"   ✅ Answer: {q.get('answer','')}")
            if q.get("explain"):
                print(f"   Why: {q.get('explain')}")

    # Save to DOCX
    timestamp = datetime.datetime.now().strftime("%Y%m%d-%H%M")
    base = safe_filename(f"{exam}_{topic}" + (f"_{focus}" if focus else ""))
    out_docx = f"{base}_{timestamp}.docx"
    try:
        write_docx(title, guide_md, quiz, out_docx)
        print(f"\n✅ Saved Word document: {out_docx}")
    except Exception as e:
        print(f"\n⚠️ Could not save .docx: {e}")

if __name__ == "__main__":
    main()
