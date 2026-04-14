# IEEE UTD Initiatives Meeting Deck Generator

A Python/FastAPI web app that turns raw meeting notes into a branded `.pptx`
slide deck for the IEEE UTD student chapter Events team.

Paste your notes → select optional slides → click **Generate Deck** → download
your `.pptx` → import into Canva for final polish.

---

## Requirements

- Python 3.10 or later
- An [Anthropic API key](https://console.anthropic.com/)

---

## Setup

### 1. Install dependencies

```bash
cd ieeeutd-meeting-deck-generator
pip install -r requirements.txt
```

### 2. Configure your API key

```bash
cp .env.example .env
```

Open `.env` and replace the placeholder with your real key:

```
ANTHROPIC_API_KEY=sk-ant-...
```

### 3. Place your asset files

The app references three asset files that you must provide before running.
They are **not** included in this repository.

| File | Where to place it | What it is |
|------|------------------|------------|
| `templates/base_template.pptx` | `templates/` folder | Canva-exported title slide with IEEE UTD logo, gradient background, and text placeholders containing **"initiatives committee meeting"** and **"MM/DD"** |
| `assets/background.png` | `assets/` folder | Bare background image (gradient + texture, no text/logo) exported from Canva |
| `assets/logo.png` | `assets/` folder | IEEE UTD logo as a standalone PNG (used in the web UI header) |

> **Template note:** The app replaces every `MM/DD` text run on the first slide
> with the meeting date extracted from your notes.  Make sure your Canva title
> slide uses exactly `MM/DD` as the date placeholder text.

---

## Running the app

```bash
uvicorn main:app --reload
```

Then open **http://localhost:8000** in your browser.

---

## How to use

1. Paste your freeform meeting notes into the text area.
2. Check any optional slides you need (Announcements, Shoutouts, Budget / Logistics).
3. Optionally describe a custom slide in the text field.
4. Click **Generate Deck**.
5. When the download link appears, click it to save your `.pptx`.
6. Import the file into Canva for any final visual polish.

---

## Slide order

| # | Slide | Always included? |
|---|-------|-----------------|
| 1 | Title / Cover | Yes |
| 2 | Upcoming Events | Yes |
| 3 | Action Items | Yes |
| 4 | Announcements | Optional |
| 5 | Shoutouts | Optional |
| 6 | Budget / Logistics | Optional |
| 7 | Custom Slide | Optional |

---

## Project structure

```
ieeeutd-meeting-deck-generator/
├── main.py              # FastAPI routes
├── agent.py             # Claude API integration
├── slide_builder.py     # python-pptx slide generation
├── templates/
│   ├── index.html       # Web UI
│   └── base_template.pptx  ← you place this here
├── assets/
│   ├── background.png   ← you place this here
│   └── logo.png         ← you place this here
├── outputs/             # Generated .pptx files (auto-created; gitignored)
├── requirements.txt
├── .env.example
├── .gitignore
└── README.md
```

---

## Notes

- Generated files are saved to `outputs/` and cleaned up automatically after
  1 hour.
- The Anthropic API key is loaded from `.env` via `python-dotenv` and is never
  hard-coded.
- `assets/logo.png` is also referenced as a constant in `slide_builder.py` for
  easy future use (e.g., placing the logo on non-title slides).
