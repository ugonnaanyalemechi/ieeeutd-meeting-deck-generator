"""
agent.py — Anthropic API integration for IEEE UTD Meeting Deck Generator.

Sends raw meeting notes to Claude (claude-sonnet-4-6) and receives structured
JSON representing each slide's content.  Retries once on malformed JSON.
"""

import json
import os
import re

import anthropic
from dotenv import load_dotenv

load_dotenv()

client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])

# ---------------------------------------------------------------------------
# System prompt (cached for efficiency)
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """\
You are a meeting content parser for the IEEE UTD student chapter Events team.

Your job is to read raw meeting notes and return structured information as a \
single valid JSON object.

Rules:
- Return ONLY a valid JSON object. No markdown code fences, no explanation, \
no preamble — raw JSON only.
- For any required key whose data is missing from the notes, return an empty \
array [] or a placeholder string; never omit a required key.
- meeting_date: extract as "MM/DD" (e.g. "04/14"). If not found, return "MM/DD".
- events_rundown entries: include every event mentioned; keep descriptions \
concise (one sentence).
- task_assignments entries: capture every action item, owner, and due date \
mentioned.
- custom_slide: infer a concise professional title and 3–5 bullet points from \
the user's description and the meeting content.
- Keep all text concise and professional.
"""


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def parse_content(
    raw_text: str,
    optional_slides: list[str],
    custom_description: str,
) -> dict:
    """
    Call Claude to parse raw meeting notes into structured slide data.

    Parameters
    ----------
    raw_text:           Freeform meeting notes pasted by the user.
    optional_slides:    List of optional slide keys requested
                        (e.g. ["announcements", "shoutouts"]).
    custom_description: Free-text description of a custom slide, or "".

    Returns
    -------
    A dict matching the JSON schema described in SYSTEM_PROMPT.

    Raises
    ------
    ValueError   – JSON could not be parsed after one retry.
    RuntimeError – Anthropic API error.
    """
    has_custom = bool(custom_description and custom_description.strip())
    schema_example = _build_schema_example(optional_slides, has_custom)

    base_user_message = (
        f"Return a JSON object matching this schema example:\n"
        f"{schema_example}\n\n"
        f"Requested optional slides: "
        f"{', '.join(optional_slides) if optional_slides else 'none'}\n"
        f"Custom slide description: "
        f"{custom_description.strip() if has_custom else 'none'}\n\n"
        f"Meeting notes:\n{raw_text}"
    )

    messages = [{"role": "user", "content": base_user_message}]
    last_raw: str = ""

    for attempt in range(2):
        try:
            response = client.messages.create(
                model="claude-sonnet-4-6",
                max_tokens=2048,
                system=[
                    {
                        "type": "text",
                        "text": SYSTEM_PROMPT,
                        "cache_control": {"type": "ephemeral"},
                    }
                ],
                messages=messages,
            )

            last_raw = response.content[0].text.strip()
            # Strip accidental markdown fences
            cleaned = re.sub(r"^```(?:json)?\s*", "", last_raw)
            cleaned = re.sub(r"\s*```$", "", cleaned).strip()
            return json.loads(cleaned)

        except json.JSONDecodeError:
            if attempt == 0:
                # Append the bad response and ask Claude to fix it
                messages.append({"role": "assistant", "content": last_raw})
                messages.append(
                    {
                        "role": "user",
                        "content": (
                            "Your previous response was not valid JSON. "
                            "Return ONLY the raw JSON object with no markdown "
                            "fences and no extra text."
                        ),
                    }
                )
                continue
            raise ValueError(
                "Could not parse the AI response as JSON after one retry. "
                "Please try again or simplify your meeting notes."
            )

        except anthropic.APIError as e:
            raise RuntimeError(f"Anthropic API error: {e}")

    # Should never reach here
    raise ValueError("Unexpected error in parse_content.")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _build_schema_example(optional_slides: list[str], has_custom: bool) -> str:
    """Build a JSON schema example that tells Claude exactly what to return."""
    schema: dict = {
        "meeting_date": "MM/DD",
        "events_rundown": [
            {"name": "Event Name", "date": "Date", "description": "Brief description"}
        ],
        "task_assignments": [
            {"owner": "Person", "task": "Task description", "due_date": "Due date"}
        ],
    }

    if "announcements" in optional_slides:
        schema["announcements"] = ["Announcement text"]

    if "shoutouts" in optional_slides:
        schema["shoutouts"] = ["Shoutout text"]

    if "budget_logistics" in optional_slides:
        schema["budget_logistics"] = [
            {"item": "Item name", "estimated_cost": "$0.00", "notes": "Notes"}
        ]

    if has_custom:
        schema["custom_slide"] = {
            "title": "Inferred slide title",
            "bullets": ["Bullet point one", "Bullet point two"],
        }

    return json.dumps(schema, indent=2)
