import os
from pathlib import Path
from docx import Document
from dotenv import load_dotenv
from openai import OpenAI

# ---------- CONFIG ----------
INPUT_DOC  = r"C:\Users\YourName\Desktop\Questions.docx"      # Your existing doc with 5 questions
OUTPUT_DOC = r"C:\Users\YourName\Desktop\Questions_Filled.docx"
MODEL = "gpt-4o-mini"   # economical + strong; you can switch to "gpt-4.1" for max quality
TEMPERATURE = 0.2       # low = concise, factual
# Optional: If you have brief context to ground answers (paste text below)
BACKGROUND_CONTEXT = """
# Optional reference/context
# Put short, relevant facts here if you want answers grounded to your domain.
""".strip()
# ----------------------------

load_dotenv()
api_key = os.getenv("OPENAI_API_KEY")
if not api_key:
    raise RuntimeError("OPENAI_API_KEY not found. Put it in a .env file or environment.")

client = OpenAI(api_key=api_key)

def is_question(text: str) -> bool:
    t = (text or "").strip()
    return bool(t) and t.endswith("?")

def answer_with_openai(question: str, context: str = "") -> str:
    sys_msg = (
        "You are a precise assistant. Answer clearly, concisely, and factually. "
        "If the question is ambiguous, give the most common, well-accepted answer."
    )
    user_msg = f"""Answer the question below. If useful, use the provided context.

Question: {question}

Context (optional):
{context if context else "N/A"}
"""
    resp = client.chat.completions.create(
        model=MODEL,
        temperature=TEMPERATURE,
        messages=[
            {"role": "system", "content": sys_msg},
            {"role": "user", "content": user_msg},
        ],
    )
    return resp.choices[0].message.content.strip()

def main():
    in_path = Path(INPUT_DOC)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    # Read the original doc
    src = Document(str(in_path))

    # Create an output doc, preserving all paragraphs,
    # and inserting an "Answer: ..." line right after each question.
    out = Document()
    out.add_heading("Answered Questions", level=1)

    question_count = 0
    for p in src.paragraphs:
        text = (p.text or "").strip()
        # Copy the original paragraph
        out.add_paragraph(text)

        # If it looks like a question, generate & insert the answer
        if is_question(text):
            question_count += 1
            try:
                ans = answer_with_openai(text, BACKGROUND_CONTEXT)
            except Exception as e:
                ans = f"Error generating answer: {e}"
            out.add_paragraph(f"Answer: {ans}")
            out.add_paragraph("")  # blank line after each Q&A

    out.save(OUTPUT_DOC)
    print(f"Done. Detected {question_count} question(s).")
    print(f"Created: {OUTPUT_DOC}")

if __name__ == "__main__":
    main()
