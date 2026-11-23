"""Week 1 exercise: send one defect description to an LLM and print the answer.
Fill this in during Lesson 1 together with Claude.
"""
# TODO: load API key from app.core.config.settings
# TODO: call the LLM
# TODO: print the response


from google import genai
from google.genai import types

from app.core.config import settings

# Synthetic defect text, not from any real system
DEFECT = (
    "Image viewer crashes with a null pointer exception when a user opens "
    "a study with more than 500 slices and clicks Export to PDF."
)

SYSTEM_PROMPT = (
    "You are a defect triage assistant for a medical imaging software team. "
    "Classify the defect into one category: UI, Performance, Crash, Data, Security, Other. "
    "Reply with the category and one sentence of reasoning."
)


def main() -> None:
    client = genai.Client(api_key=settings.google_api_key)

    response = client.models.generate_content(
        model=settings.gemini_model,
        contents=DEFECT,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            temperature=0.0,
        ),
    )

    print("RESPONSE:", response.text)
    print("TOKENS:", response.usage_metadata)


if __name__ == "__main__":
    main()