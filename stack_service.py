import json
import os
import re
from typing import List, Tuple

from flask import Flask, render_template, request, flash
from openai import OpenAI


OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
openai_client = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY else None

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("FLASK_SECRET_KEY", "stack-secret")


STACK_PROMPT = (
    "You analyze job descriptions and summarize the concrete technologies mentioned.\n"
    "Return ONLY valid JSON with two keys:\n"
    '  \"sentence\": one sentence under 216 characters that begins with \"Tech stack:\" and lists the most important '
    "technologies, tools, and frameworks separated by commas.\n"
    '  \"keywords\": an array of 8-12 concise technology keywords extracted from the job description (examples: '
    '"python", "ros2", "linux", "cloud apis").\n'
    "Do not include any explanatory text before or after the JSON.\n\n"
    "Job description:\n{job_desc}"
)


def call_openai_json(prompt: str) -> dict:
    if not openai_client:
        return {}
    try:
        response = openai_client.chat.completions.create(
            model="gpt-4.1",
            temperature=0,
            messages=[
                {"role": "system", "content": "You are an expert at extracting concise tech stacks."},
                {"role": "user", "content": prompt},
            ],
        )
        content = response.choices[0].message.content.strip()
        start = content.find("{")
        if start != -1:
            content = content[start:]
        return json.loads(content)
    except Exception as exc:
        print(f"[ERROR] OpenAI call failed: {exc}")
        return {}


def keywords_from_sentence(sentence: str) -> List[str]:
    cleaned = sentence.replace("•", ",").replace(";", ",").replace("|", ",")
    parts = re.split(r",| and ", cleaned)
    keywords = []
    for part in parts:
        token = re.sub(r"[^A-Za-z0-9\+#\/\.\s-]", "", part).strip()
        if not token:
            continue
        words = [w for w in token.split() if len(w) > 1 or w.upper() in {"AI", "ML"}]
        normalized = ' '.join(words)
        if normalized:
            keywords.append(normalized)
    return keywords


def extract_stack_sentence(job_desc: str) -> Tuple[str, List[str]]:
    payload = call_openai_json(STACK_PROMPT.format(job_desc=job_desc))
    sentence = ""
    keywords: List[str] = []
    if isinstance(payload, dict):
        sentence = payload.get("sentence", "") or ""
        raw_keywords = payload.get("keywords", [])
        if isinstance(raw_keywords, list):
            keywords = [kw.strip() for kw in raw_keywords if isinstance(kw, str) and kw.strip()]

    if not sentence and job_desc:
        fallback_tokens = re.findall(r"[A-Za-z0-9\+#\.\/]+", job_desc)
        dedup = []
        for token in fallback_tokens:
            token = token.strip("-")
            if token and token not in dedup:
                dedup.append(token)
        sentence = "Tech stack: " + ", ".join(dedup[:10])
        keywords = dedup[:12]

    if not keywords:
        keywords = keywords_from_sentence(sentence)
    if sentence and not sentence.lower().startswith("tech stack"):
        sentence = "Tech stack: " + sentence
    return sentence.strip(), keywords[:12]


@app.route("/", methods=["GET", "POST"])
def index():
    sentence = ""
    keywords: List[str] = []
    job_desc = ""
    if request.method == "POST":
        job_desc = request.form.get("job_description", "").strip()
        if not job_desc:
            flash("Please enter a job description.", "error")
        else:
            sentence, keywords = extract_stack_sentence(job_desc)
            if not sentence:
                flash("Unable to extract stacks. Please try again.", "error")
    return render_template(
        "stack_service.html",
        sentence=sentence,
        keywords=keywords,
        job_description=job_desc,
    )


if __name__ == "__main__":
    port = int(os.getenv("STACK_PORT", 8100))
    app.run(host="0.0.0.0", port=port)
