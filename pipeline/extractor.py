"""
AI extraction using GPT-4o-mini.
Supports text mode and vision mode.
Now captures extra resume sections not in the Elliot template.
"""

import json
from openai import OpenAI
from models.resume_schema import ResumeData
from pipeline.parser import ParseResult

SYSTEM_PROMPT = """You are an expert resume parser for Elliot Systems LLC.
Extract ALL information from the provided resume and return ONLY a valid JSON object.
Do NOT add markdown, explanation, or code fences. Return raw JSON only.

Required JSON structure:

{
  "candidate_name": "Full name of the candidate",
  "title_role": "Their professional title or role (e.g. Senior Software Engineer)",
  "city_country": "City, Country (e.g. Houston, USA)",
  "summary": "Professional summary paragraph exactly as written",
  "experience": [
    {
      "employer": "Company/employer name",
      "client": "Client name if mentioned, otherwise N/A",
      "title": "Job title",
      "start_date": "Month Year (e.g. Jan 2020)",
      "end_date": "Month Year or Present",
      "bullets": ["Duty or achievement 1", "Duty or achievement 2"],
      "technologies": "Comma-separated technologies used in this role, or N/A if not mentioned"
    }
  ],
  "education": [
    {
      "institution": "University or school name",
      "start_date": "Month Year or empty string",
      "end_date": "Month Year",
      "major": "Major, field of study, or practice area"
    }
  ],
  "skills_and_certifications": ["Skill or certification 1", "Skill or certification 2"],
  "extra_sections": [
    {
      "title": "Section Title (e.g. Publications, Volunteer Work, Languages, Awards, Projects, Hobbies, References)",
      "content": ["Item 1", "Item 2", "Item 3"]
    }
  ]
}

RULES:
1. Extract ALL text EXACTLY as written. Do NOT paraphrase, reword, or improve anything.
2. If a field is not found in the resume, use "" for strings or [] for arrays.
3. For experience: look for client names, consulting engagements, or "Client:" references. Use "N/A" if no client.
4. For technologies: extract tech stack, tools, languages, frameworks per role. Use "N/A" if none.
5. Keep experience entries in order (usually most recent first).
6. Each bullet point should be a separate string in the bullets array.
7. Skills and certifications go into ONE combined array.
8. CRITICAL — extra_sections: If the resume contains ANY sections that DO NOT fit into the fields above
   (e.g., Publications, Volunteer Work, Languages, Awards, Projects, Hobbies, References, Interests,
   Professional Affiliations, Open Source, Patents, Speaking Engagements, or ANY other section),
   you MUST capture them in "extra_sections". Each entry needs a "title" (the section heading as written)
   and "content" (array of items/bullets as written). Do NOT skip or ignore any section.
9. Do NOT invent or hallucinate any information.
10. Return ONLY the JSON object. No markdown. No code fences. No explanation."""

MAX_RETRIES = 2


def _build_text_messages(raw_text: str) -> list:
    return [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": f"Extract all information from this resume:\n\n{raw_text}"},
    ]


def _build_vision_messages(images_base64: list) -> list:
    content = []
    content.append({
        "type": "text",
        "text": "Extract all information from this resume. The resume pages are provided as images below."
    })
    for img_b64 in images_base64:
        content.append({
            "type": "image_url",
            "image_url": {
                "url": f"data:image/png;base64,{img_b64}",
                "detail": "high"
            }
        })
    return [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": content},
    ]


def extract_resume_data(parse_result: ParseResult, api_key: str) -> ResumeData:
    client = OpenAI(api_key=api_key)

    if parse_result.source_type == "vision" and parse_result.has_images:
        messages = _build_vision_messages(parse_result.images_base64)
        mode_label = "VISION"
    elif parse_result.has_enough_text:
        messages = _build_text_messages(parse_result.text)
        mode_label = "TEXT"
    else:
        if parse_result.has_images:
            messages = _build_vision_messages(parse_result.images_base64)
            mode_label = "VISION (fallback)"
        else:
            messages = _build_text_messages(parse_result.text)
            mode_label = "TEXT (limited)"

    print(f"    ℹ Extraction mode: {mode_label}")

    last_error = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = client.chat.completions.create(
                model="gpt-4o-mini",
                response_format={"type": "json_object"},
                temperature=0,
                max_tokens=4096,
                messages=messages,
            )

            content = response.choices[0].message.content
            data_dict = json.loads(content)
            resume = ResumeData(**data_dict)
            print(f"    ✓ AI extraction successful (attempt {attempt}, mode: {mode_label})")
            return resume

        except json.JSONDecodeError as e:
            last_error = e
            print(f"    ⚠ JSON parse error on attempt {attempt}: {e}")
        except Exception as e:
            last_error = e
            print(f"    ⚠ Extraction error on attempt {attempt}: {e}")

    raise RuntimeError(f"AI extraction failed after {MAX_RETRIES} attempts: {last_error}")
