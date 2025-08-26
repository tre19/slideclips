"""SlideClips FastAPI application.

Receives a PowerPoint file, extracts structured text, generates slide images,
produces narration via TTS, and compiles a final video.
"""

import os
import shutil
from typing import List

from fastapi import FastAPI, File, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

app = FastAPI()
templates = Jinja2Templates(directory="templates")

# Mount static directories
app.mount("/outputs", StaticFiles(directory="outputs"), name="outputs")


@app.get("/clapperboard.png")
async def favicon():
    from fastapi.responses import FileResponse
    return FileResponse("static/clapperboard.png")


@app.get("/files")
def list_files() -> JSONResponse:
    """Return a JSON list of MP4 files in the outputs folder."""
    files_dir = "outputs"
    if not os.path.exists(files_dir):
        return JSONResponse(content=[])
    files = os.listdir(files_dir)
    mp4_files = [f for f in files if f.lower().endswith(".mp4")]
    return JSONResponse(content=mp4_files)


@app.get("/", response_class=HTMLResponse)
async def home(request: Request) -> HTMLResponse:
    """Render the homepage template."""
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/upload/", response_class=HTMLResponse)
async def upload_file(request: Request, file: UploadFile = File(...)) -> HTMLResponse:
    """Handle PPTX file upload and generate video with narration."""
    os.makedirs("uploads", exist_ok=True)
    os.makedirs("outputs", exist_ok=True)

    pptx_path = f"uploads/{file.filename}"
    with open(pptx_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    # 1. Extract slide text
    slide_texts = extract_structured_text(pptx_path)

    # 2. Generate slide images
    slides_dir = f"uploads/{os.path.splitext(file.filename)[0]}_slides"
    slide_paths = create_slide_images(slide_texts, slides_dir)

    # 3. Generate narration
    audio_dir = f"uploads/{os.path.splitext(file.filename)[0]}_audio"
    audio_paths = create_audio_narration(slide_texts, audio_dir)

    # 4. Build video
    video_path = f"outputs/{os.path.splitext(file.filename)[0]}.mp4"
    build_video(slide_paths, audio_paths, video_path)

    return templates.TemplateResponse(
        "success.html",
        {
            "request": request,
            "filename": file.filename,
            "video_path": f"/download/{os.path.basename(video_path)}",
        },
    )


@app.get("/download/{filename}")
async def download_file(filename: str) -> RedirectResponse:
    """Redirect to the static video file for download."""
    from fastapi.responses import RedirectResponse

    file_path = os.path.join("outputs", filename)
    if os.path.exists(file_path):
        return RedirectResponse(url=f"/outputs/{filename}")
    return {"error": "File not found"}


def extract_structured_text(pptx_path: str) -> List[dict]:
    """Extract headings and subpoints from PPTX slides."""
    from pptx import Presentation

    prs = Presentation(pptx_path)
    slides_data = []

    for slide in prs.slides:
        slide_content = {"heading": "", "subpoints": []}
        for shape in slide.shapes:
            if not hasattr(shape, "text"):
                continue
            text = shape.text.strip()
            if not text:
                continue
            if shape.text_frame and shape.text_frame.paragraphs:
                font_size = shape.text_frame.paragraphs[0].font.size
                if font_size and font_size.pt >= 24:
                    slide_content["heading"] = text
                else:
                    slide_content["subpoints"].append(text)
        slides_data.append(slide_content)

    return slides_data


def create_slide_images(slides_data: List[dict], output_dir: str) -> List[str]:
    """Generate images for each slide."""
    import os
    from PIL import Image, ImageDraw, ImageFont

    os.makedirs(output_dir, exist_ok=True)
    slide_paths = []

    for i, slide in enumerate(slides_data):
        text = slide.get("heading", "") + "\n" + "\n".join(slide.get("subpoints", []))

        img = Image.new("RGB", (1280, 720), color="white")
        draw = ImageDraw.Draw(img)
        try:
            font = ImageFont.truetype("arial.ttf", 40)
        except OSError:
            font = ImageFont.load_default()
        draw.multiline_text((50, 50), text, fill="black", font=font)
        path = os.path.join(output_dir, f"slide_{i}.png")
        img.save(path)
        slide_paths.append(path)

    return slide_paths


def create_audio_narration(slides_data: List[dict], audio_dir: str) -> List[str]:
    """Generate narration MP3 files for each slide."""
    import os
    from gtts import gTTS

    os.makedirs(audio_dir, exist_ok=True)
    audio_paths = []

    for i, slide in enumerate(slides_data):
        text = slide.get("heading", "") + ". " + ". ".join(slide.get("subpoints", []))
        text = text.strip() or "Slide"

        tts = gTTS(text)
        path = os.path.join(audio_dir, f"slide_{i}.mp3")
        tts.save(path)
        audio_paths.append(path)

    return audio_paths


def build_video(slide_paths: List[str], audio_paths: List[str], output_path: str) -> None:
    """Combine slide images and narration into a single MP4 video."""
    from moviepy import ImageClip, AudioFileClip, concatenate_videoclips

    clips = []

    for img_path, audio_path in zip(slide_paths, audio_paths):
        audio_clip = AudioFileClip(audio_path)
        img_clip = ImageClip(img_path).set_duration(audio_clip.duration)
        img_clip = img_clip.set_audio(audio_clip)
        clips.append(img_clip)

    final_clip = concatenate_videoclips(clips)
    final_clip.write_videofile(output_path, fps=24)
