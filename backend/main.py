#!/usr/bin/env python3
"""
Auto PPT Generator - FastAPI backend

Features:
- Accepts bulk text/markdown + optional guidance
- Accepts a user-supplied LLM API key + provider (openai|anthropic|gemini)
- Accepts a PowerPoint template/presentation (.pptx/.potx)
- Generates a new .pptx following the template's look and feel (reusing images where appropriate)
- Never stores API keys; only uses them for the current request
- Optional: auto-generate speaker notes via LLM if requested
"""
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import Optional, List
import tempfile
import shutil
import os
import uuid
import re

from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# ------------- LLM Provider Abstraction -------------
# Implement a very small wrapper so users can choose any provider
# and pass their own key at runtime. We DO NOT store the key.
class LLMClient:
    def __init__(self, provider: Optional[str], api_key: Optional[str]):
        self.provider = (provider or "").strip().lower()
        self.api_key = (api_key or "").strip()
        self.enabled = bool(self.provider and self.api_key)

        # Lazy imports only when needed
        self._client = None

        if self.enabled:
            if self.provider == "openai":
                try:
                    from openai import OpenAI
                    self._client = OpenAI(api_key=self.api_key)
                except Exception as e:
                    raise HTTPException(status_code=400, detail=f"OpenAI init error: {e}")
            elif self.provider == "anthropic":
                try:
                    import anthropic
                    self._client = anthropic.Anthropic(api_key=self.api_key)
                except Exception as e:
                    raise HTTPException(status_code=400, detail=f"Anthropic init error: {e}")
            elif self.provider in ("google", "gemini", "google-gemini"):
                try:
                    import google.generativeai as genai
                    genai.configure(api_key=self.api_key)
                    self._client = genai
                except Exception as e:
                    raise HTTPException(status_code=400, detail=f"Gemini init error: {e}")
            else:
                raise HTTPException(status_code=400, detail=f"Unsupported provider: {self.provider}")

    def summarize_to_slides(self, text: str, guidance: Optional[str], max_slides: int = 25) -> List[dict]:
        """
        Returns a list of slides with structure:
        [{'title': '...', 'bullets': ['...','...'], 'notes': '... (optional)'}]
        If no provider/key is supplied, fall back to a heuristic chunker.
        """
        base_instruction = (
            "You are a presentation architect. Convert the following text into a clean slide outline. "
            "Use concise slide titles and 3-6 bullet points per slide. Keep bullets short phrases, not sentences. "
            "Return JSON of the form: [{\"title\":\"...\",\"bullets\":[\"...\"],\"notes\":\"optional\"}]. "
            f"Limit to around {max_slides} slides. "
        )
        if guidance:
            base_instruction += f"Guidance: {guidance}. "

        if not self.enabled:
            # Heuristic fallback: split by markdown headings or paragraphs
            return heuristic_slide_mapper(text, max_slides=max_slides)

        # Provider-specific calls
        try:
            if self.provider == "openai":
                # Responses API (JSON mode) style
                resp = self._client.chat.completions.create(
                    model="gpt-4o-mini",
                    messages=[
                        {"role": "system", "content": base_instruction},
                        {"role": "user", "content": text},
                    ],
                    temperature=0.3,
                )
                content = resp.choices[0].message.content
                return robust_json_extract(content)

            elif self.provider == "anthropic":
                # Claude JSON-ish instruction
                message = self._client.messages.create(
                    model="claude-3-5-sonnet-latest",
                    max_tokens=4096,
                    temperature=0.3,
                    system=base_instruction,
                    messages=[{"role":"user","content":text}],
                )
                # Anthropic returns content as a list of blocks
                content = ""
                for block in message.content:
                    if hasattr(block, "text"):
                        content += block.text + "\n"
                    elif isinstance(block, dict) and block.get("type") == "text":
                        content += block.get("text","") + "\n"
                return robust_json_extract(content)

            else: # gemini
                model = self._client.GenerativeModel("gemini-1.5-flash")
                gen = model.generate_content(base_instruction + "\n\n" + text)
                content = gen.text or ""
                return robust_json_extract(content)

        except Exception as e:
            # If the LLM fails, fall back gracefully
            return heuristic_slide_mapper(text, max_slides=max_slides)

def robust_json_extract(s: str) -> List[dict]:
    """
    Try to find a JSON array in a possibly chatty LLM response.
    """
    import json, re
    match = re.search(r'\[\s*\{.*\}\s*\]', s, re.S)
    if not match:
        return []
    try:
        data = json.loads(match.group(0))
        # Basic normalization
        cleaned = []
        for item in data:
            title = (item.get("title") or "Slide").strip()
            bullets = item.get("bullets") or []
            bullets = [str(b).strip() for b in bullets if str(b).strip()]
            notes = (item.get("notes") or "").strip()
            cleaned.append({"title": title, "bullets": bullets, "notes": notes})
        return cleaned
    except Exception:
        return []

def heuristic_slide_mapper(text: str, max_slides: int = 25) -> List[dict]:
    """
    Very simple non-LLM slide mapping:
    - If markdown headings exist, split on them
    - Else chunk paragraphs into slide-sized groups
    """
    slides = []
    # Split on markdown headings
    parts = re.split(r'(?m)^\s{0,3}#{1,6}\s+', text)
    if len(parts) > 1:
        # First part might be leading text
        for chunk in parts:
            chunk = chunk.strip()
            if not chunk:
                continue
            # Title = first line
            lines = [ln.strip() for ln in chunk.splitlines() if ln.strip()]
            if not lines:
                continue
            title = lines[0][:80]
            body = lines[1:]
            bullets = []
            for ln in body:
                # treat list markers as bullets, else compress sentences
                m = re.match(r'^[-*+]\s+(.*)$', ln)
                if m:
                    bullets.append(m.group(1).strip())
                else:
                    bullets.extend(split_to_bullets(ln))
            bullets = bullets[:6] if bullets else []
            slides.append({"title": title or "Slide", "bullets": bullets[:6], "notes": ""})
            if len(slides) >= max_slides:
                break
    else:
        # No headings: chunk by sentences
        sentences = re.split(r'(?<=[.!?])\s+', text.strip())
        chunk_size = 5
        for i in range(0, len(sentences), chunk_size*2):
            chunk = " ".join(sentences[i:i+chunk_size*2]).strip()
            if not chunk:
                continue
            title = (chunk[:60] + "...") if len(chunk) > 60 else chunk
            bullets = split_to_bullets(chunk)[:6]
            slides.append({"title": title or "Slide", "bullets": bullets, "notes": ""})
            if len(slides) >= max_slides:
                break
    if not slides:
        slides = [{"title": "Overview", "bullets": split_to_bullets(text)[:6], "notes": ""}]
    return slides

def split_to_bullets(paragraph: str) -> List[str]:
    # naive sentence split
    parts = re.split(r'(?<=[.!?])\s+', paragraph.strip())
    bullets = []
    for p in parts:
        p = p.strip("-• ").strip()
        if not p:
            continue
        # compress to short phrase
        if len(p) > 110:
            p = p[:107] + "..."
        bullets.append(p)
    return bullets

# ------------- Template Parsing & Style Helpers -------------
class TemplateStyle:
    def __init__(self):
        self.font_name = None
        self.font_size = Pt(20)
        self.title_font_size = Pt(32)
        self.theme_colors = [RGBColor(0,0,0)]
        self.title_alignment = PP_ALIGN.LEFT
        self.body_alignment = PP_ALIGN.LEFT
        self.picture_shapes = []  # list of (image_blob, width, height)

def extract_template_style(prs: Presentation) -> TemplateStyle:
    style = TemplateStyle()
    # Try to infer fonts from slide master or first layout
    try:
        # Titles
        for layout in prs.slide_layouts:
            for shp in layout.shapes:
                if not hasattr(shp, "has_text_frame"): 
                    if shp.shape_type == 13:  # picture
                        try:
                            image = shp.image
                            style.picture_shapes.append((image.blob, shp.width, shp.height))
                        except Exception:
                            pass
                    continue
                if shp.has_text_frame and shp.text_frame:
                    for p in shp.text_frame.paragraphs:
                        for run in p.runs:
                            if run.font and run.text and not style.font_name:
                                style.font_name = run.font.name or style.font_name
                                if run.font.size:
                                    style.font_size = run.font.size
    except Exception:
        pass

    # Basic theme colors fallback: pull scheme colors if possible
    try:
        theme = prs.theme
        if theme and theme.theme_elements and theme.theme_elements.clr_scheme:
            scheme = theme.theme_elements.clr_scheme
            colors = []
            # Collect a few scheme colors
            for attr in ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]:
                try:
                    rgb = getattr(scheme, attr).rgb
                    colors.append(RGBColor(rgb[0], rgb[1], rgb[2]))
                except Exception:
                    continue
            if colors:
                style.theme_colors = colors
    except Exception:
        pass

    return style

def add_textbox(slide, left, top, width, height, text, font_name, font_size, align=PP_ALIGN.LEFT):
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    if run.font:
        if font_name:
            run.font.name = font_name
        if font_size:
            run.font.size = font_size
    return tx

def apply_bullets(slide, placeholder, bullets, font_name, font_size, align=PP_ALIGN.LEFT):
    tf = placeholder.text_frame
    tf.clear()
    for i, b in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.level = 0
        p.alignment = align
        run = p.add_run()
        run.text = b
        if run.font:
            if font_name:
                run.font.name = font_name
            if font_size:
                run.font.size = font_size

def copy_first_picture(style: TemplateStyle, slide):
    if not style.picture_shapes:
        return
    blob, width, height = style.picture_shapes[0]
    try:
        slide.shapes.add_picture(image_file=blob, left=Inches(0.5), top=Inches(5.0), width=None, height=Inches(1.5))
    except Exception:
        pass

# ------------- FastAPI Setup -------------
app = FastAPI(title="Auto PPT Generator", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.post("/api/generate")
async def generate_pptx(
    text: str = Form(...),
    guidance: Optional[str] = Form(None),
    provider: Optional[str] = Form(None),
    api_key: Optional[str] = Form(None),
    speaker_notes: Optional[bool] = Form(False),
    template_file: UploadFile = File(...),
):
    if not template_file.filename.lower().endswith((".pptx", ".potx")):
        raise HTTPException(status_code=400, detail="Please upload a .pptx or .potx file")

    # Save template to temp
    tmpdir = tempfile.mkdtemp(prefix="autoppt_")
    try:
        template_path = os.path.join(tmpdir, f"template_{uuid.uuid4().hex}.pptx")
        with open(template_path, "wb") as f:
            f.write(await template_file.read())

        # Parse template
        template_prs = Presentation(template_path)
        style = extract_template_style(template_prs)

        # Build slide outline
        llm = LLMClient(provider, api_key)
        slides = llm.summarize_to_slides(text, guidance, max_slides=25)
        if not slides:
            raise HTTPException(status_code=500, detail="Failed to map text to slides.")

        # Create output presentation using the template's theme by starting from template
        out_prs = Presentation(template_path)

        # Clear any initial slides if present (start fresh with same theme)
        while len(out_prs.slides._sldIdLst):
            rId = out_prs.slides._sldIdLst[0].rId
            out_prs.part.drop_rel(rId)
            del out_prs.slides._sldIdLst[0]

        # Choose a default layout (title + content if exists)
        layout_idx = None
        for i, layout in enumerate(template_prs.slide_layouts):
            namestr = (layout.name or "").lower()
            if "title" in namestr and ("content" in namestr or "text" in namestr or "body" in namestr):
                layout_idx = i
                break
        if layout_idx is None:
            layout_idx = 0

        # Build slides
        for s in slides:
            sl = out_prs.slides.add_slide(out_prs.slide_layouts[layout_idx])
            # Try to fill title and body placeholders
            title_placeholder = None
            body_placeholder = None
            for shp in sl.shapes:
                if shp.is_placeholder:
                    phf = shp.placeholder_format
                    if phf.type == 1:  # TITLE
                        title_placeholder = shp
                    elif phf.type in (2, 7):  # BODY/CONTENT
                        body_placeholder = shp

            title_text = s.get("title") or "Slide"
            bullets = s.get("bullets") or []
            notes = s.get("notes") or ""

            # Title
            if title_placeholder and hasattr(title_placeholder, "text_frame"):
                tf = title_placeholder.text_frame
                tf.text = ""
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                run = p.add_run()
                run.text = title_text
                if run.font:
                    if style.font_name:
                        run.font.name = style.font_name
                    run.font.size = style.title_font_size
            else:
                add_textbox(sl, Inches(0.5), Inches(0.7), Inches(9), Inches(1.0), title_text, style.font_name, style.title_font_size, PP_ALIGN.LEFT)

            # Body
            if body_placeholder and hasattr(body_placeholder, "text_frame"):
                apply_bullets(sl, body_placeholder, bullets, style.font_name, style.font_size, style.body_alignment)
            else:
                # Add a manual text box if no body placeholder
                add_textbox(sl, Inches(0.5), Inches(1.8), Inches(9), Inches(4.5), "\n".join("• " + b for b in bullets), style.font_name, style.font_size, PP_ALIGN.LEFT)

            # Reuse first picture from template (optional, basic heuristic)
            copy_first_picture(style, sl)

            # Speaker notes
            if notes:
                sl.notes_slide.notes_text_frame.text = notes

        # Save output
        out_path = os.path.join(tmpdir, f"autogen_{uuid.uuid4().hex}.pptx")
        out_prs.save(out_path)

        return FileResponse(out_path, media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation", filename="AutoGenerated.pptx")
    finally:
        # Important: cleanup temp directory after response is finished is tricky inside ASGI
        # We'll rely on OS temp cleanup. Do NOT store API keys.
        pass

@app.get("/api/health")
async def health():
    return JSONResponse({"ok": True})

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=int(os.environ.get("PORT", "8000")), reload=False)

from fastapi.staticfiles import StaticFiles
import os

# Serve frontend
frontend_path = os.path.join(os.path.dirname(__file__), "..", "frontend")
app.mount("/", StaticFiles(directory=frontend_path, html=True), name="frontend")
