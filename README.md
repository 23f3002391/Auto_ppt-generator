# Auto PPT Generator

**Your Text, Your Style – Auto-Generate a Presentation**

Create a publicly accessible web app that lets anyone turn bulk text, markdown, or prose
into a fully formatted PowerPoint presentation that matches their chosen template’s look and feel.

## Features
- Paste a large chunk of text (markdown or prose)
- Optional one-line guidance for tone/structure (e.g., "turn into an investor pitch deck")
- Provide your LLM API key of choice (OpenAI, Anthropic, Gemini) – **never stored**
- Upload a PowerPoint template or presentation (`.pptx` or `.potx`)
- App infers styles (fonts, colors, layout hints) and **reuses images from the template**
- Generates a new `.pptx` for download
- Works without an LLM as a fallback (heuristic slide mapper)

> **Note:** This project follows the provided assignment brief.

## Quickstart

### 1) Backend
```bash
cd backend
python -m venv .venv && source .venv/bin/activate  # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python main.py  # launches FastAPI on http://localhost:8000
```

### 2) Frontend (static HTML)
Just open `frontend/index.html` in your browser.  
The page assumes the backend is running on `http://localhost:8000`.

## API

`POST /api/generate`  
Form fields:
- `text`: string (required)
- `guidance`: string (optional)
- `provider`: one of `openai|anthropic|gemini` (optional)
- `api_key`: string (optional)
- `speaker_notes`: boolean-like string (optional)
- `template_file`: `.pptx` or `.potx` upload (required)

Returns: generated `.pptx` file as a download.

## Implementation Notes
- Backend uses **FastAPI** + **python-pptx**.
- Template style inference looks for layout fonts, theme colors, and reuses the first picture from the template on each slide (basic heuristic).
- Slide content is mapped by an **LLM adapter** (OpenAI/Anthropic/Gemini) or a **heuristic mapper** if no LLM is provided.
- No API keys are logged or stored.
- Error handling is basic; add rate limits, retries, and file size checks for production.

## Optional Enhancements
- Speaker notes via LLM (the JSON format supports `notes` per slide).
- Slide previews before download (render with `pptx` images or a canvas preview library).
- Preset prompts for common decks (sales, research summary, investor pitch).
- Better layout inference per placeholder type and intelligent picture reuse.

## License
MIT License – see [LICENSE](LICENSE).

## Credits
Assignment brief: "25T2 - BONUS: Auto PPT Generator".
