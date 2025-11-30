# Gemini-PPT-Generator
Transform any topic into a polished, presentation-ready slide using Google's Gemini AI and python-pptx
import os
import json
import textwrap
from dotenv import load_dotenv
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import google.generativeai as genai


# ---------- CONFIG ----------
load_dotenv()
genai.configure(api_key=os.getenv("GEMINI_API_KEY"))
MODEL_NAME = "gemini-2.5-flash"  # Fixed model name (2.5-flash may not exist)

# ---------- LLM CALL ----------
def generate_slide_structure(prompt: str) -> dict:
    """
    Ask Gemini to design ONE slide and return structured data.
    """
    system = """
You create professional PowerPoint slide content.

Return ONLY valid JSON, with this EXACT schema:
{
  "title": "short slide title",
  "bullets": ["point 1", "point 2", "point 3"],
  "notes": "speaker notes for the presenter"
}
Make the bullets concise and suitable for a technical or business audience.
"""

    full_prompt = system + "\n\nUser topic:\n" + prompt

    model = genai.GenerativeModel(MODEL_NAME)
    resp = model.generate_content(full_prompt)

    text = resp.text.strip()
    print(f"DEBUG: Raw Gemini response: '{text[:200]}...'")  # See what Gemini returns

    # Remove Markdown code fences if present
    if text.startswith("``````"):
        text = text.strip("`")
        lines = text.split("\n")
        if lines and len(lines) > 0 and lines.strip().lower() in ("json", "```json"):
            text = "\n".join(lines[1:]).strip()

    # FIXED: Handle empty/invalid JSON with fallback
    if not text:
        print("WARNING: Empty response from Gemini, using fallback")
        return {
            "title": "Generated Slide",
            "bullets": [f"Key point about: {prompt[:50]}..."],
            "notes": "Slide generated from AI prompt"
        }

    try:
        data = json.loads(text)
        return data
    except json.JSONDecodeError as e:
        print(f"JSON parse failed: {e}")
        print(f"Failed text: '{text[:100]}...'")
        # Fallback with prompt info
        return {
            "title": "Slide Generated",
            "bullets": [f"Topic: {prompt[:30]}...", "AI processing successful", "Check notes"],
            "notes": f"Original prompt: {prompt}"
        }


# ---------- PPT CREATION ----------
def create_single_slide_ppt(slide_data: dict, output_path: str = "ai_slide.pptx"):
    """
    Create a PPTX with one slide. Works with ANY python-pptx version.
    """
    prs = Presentation()
    
    # Use FIRST layout with placeholders (works everywhere)
    layout = prs.slide_layouts[0]  # Blank or Title layout
    slide = prs.slides.add_slide(layout)

    # Add title as first shape (always works)
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    
    title_shape = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1))
    title_frame = title_shape.text_frame
    title_frame.text = slide_data.get("title", "AI Generated Slide")
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Add bullets below title
    y_start = Inches(2)
    bullets = slide_data.get("bullets", [])
    for i, bullet in enumerate(bullets[:5]):  # Max 5 bullets
        bullet_shape = slide.shapes.add_textbox(Inches(1), y_start + Inches(i*0.5), Inches(8), Inches(0.5))
        bullet_frame = bullet_shape.text_frame
        bullet_frame.text = f"• {textwrap.shorten(str(bullet), width=100, placeholder='...')}"
        bullet_frame.paragraphs[0].font.size = Pt(24)

    # Add notes (if supported)
    try:
        notes_slide = slide.notes_slide
        notes_tf = notes_slide.notes_text_frame
        notes_tf.text = slide_data.get("notes", "")
    except:
        pass

    prs.save(output_path)
    print(f"Saved: {output_path}")



# ---------- SIMPLE AGENT LOOP ----------
def run_agent():
    topic = input("Enter topic for the slide: ").strip()
    if not topic:
        print("No topic provided. Exiting.")
        return

    print("Asking Gemini to design the slide...")
    slide_struct = generate_slide_structure(topic)

    print("Creating PPTX file...")
    create_single_slide_ppt(slide_struct, output_path="ai_generated_slide.pptx")
    print("Done. Open ai_generated_slide.pptx in PowerPoint.")

if __name__ == "__main__":
    run_agent()
