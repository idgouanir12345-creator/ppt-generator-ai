import io
import json
import os
import re
import uuid
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file
from huggingface_hub import InferenceClient
from pptx import Presentation
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "generated"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

ENV_FILE = BASE_DIR / ".env"
load_dotenv(dotenv_path=ENV_FILE)

DEFAULT_TEXT_MODEL = "Qwen/Qwen2.5-72B-Instruct"
DEFAULT_IMAGE_MODEL = "black-forest-labs/FLUX.1-schnell"

DEFAULT_SLIDE_COUNT = 5
MIN_SLIDES = 3
MAX_SLIDES = 10

app = Flask(__name__)

BAD_PROXY_MARKERS = (
    "127.0.0.1:9",
    "localhost:9",
    "[::1]:9",
)


def sanitize_proxy_environment() -> None:
    # Some environments inject a dummy proxy on localhost:9.
    # That makes Hugging Face API calls fail with WinError 10061.
    proxy_vars = (
        "HTTP_PROXY",
        "HTTPS_PROXY",
        "ALL_PROXY",
        "http_proxy",
        "https_proxy",
        "all_proxy",
    )

    for var_name in proxy_vars:
        value = os.getenv(var_name, "")
        lowered = value.lower().strip()
        if lowered and any(marker in lowered for marker in BAD_PROXY_MARKERS):
            os.environ.pop(var_name, None)


sanitize_proxy_environment()


@app.after_request
def add_cors_headers(response: Any) -> Any:
    response.headers.setdefault("Access-Control-Allow-Origin", "*")
    response.headers.setdefault("Access-Control-Allow-Headers", "Content-Type")
    response.headers.setdefault("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
    return response


def get_runtime_models() -> tuple[str, str]:
    load_dotenv(dotenv_path=ENV_FILE, override=True)
    text_model = os.getenv("HF_TEXT_MODEL", DEFAULT_TEXT_MODEL).strip() or DEFAULT_TEXT_MODEL
    image_model = os.getenv("HF_IMAGE_MODEL", DEFAULT_IMAGE_MODEL).strip() or DEFAULT_IMAGE_MODEL
    return text_model, image_model


def get_hf_client() -> InferenceClient:
    load_dotenv(dotenv_path=ENV_FILE, override=True)
    token = os.getenv("HF_TOKEN", "").strip().strip('"').strip("'")
    if not token or token == "hf_your_token_here":
        raise RuntimeError(
            "HF_TOKEN is missing or still a placeholder. Create a token at "
            "https://huggingface.co/settings/tokens and add it to .env."
        )
    return InferenceClient(api_key=token)


def extract_json(raw_text: str) -> dict[str, Any]:
    text = raw_text.strip()
    fenced = re.search(r"```(?:json)?\s*(\{.*\})\s*```", text, flags=re.DOTALL)
    if fenced:
        text = fenced.group(1)
    else:
        start = text.find("{")
        end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            text = text[start : end + 1]
    return json.loads(text)


def normalize_outline(data: dict[str, Any], prompt: str, slide_count: int) -> dict[str, Any]:
    title = str(data.get("presentation_title") or f"{prompt.title()} Overview").strip()
    raw_slides = data.get("slides")
    if not isinstance(raw_slides, list):
        raw_slides = []

    slides: list[dict[str, Any]] = []
    for index, raw_slide in enumerate(raw_slides[:slide_count], start=1):
        if not isinstance(raw_slide, dict):
            continue

        slide_title = str(raw_slide.get("title") or f"Slide {index}").strip()
        raw_bullets = raw_slide.get("bullets")
        bullets: list[str] = []

        if isinstance(raw_bullets, list):
            for item in raw_bullets:
                bullet = str(item).strip()
                if bullet:
                    bullets.append(bullet)

        if not bullets:
            bullets = [
                f"Main point {n} for {slide_title.lower()}."
                for n in range(1, 4)
            ]

        image_prompt = str(
            raw_slide.get("image_prompt")
            or f"Professional presentation image about {slide_title}"
        ).strip()

        slides.append(
            {
                "title": slide_title,
                "bullets": bullets[:5],
                "image_prompt": image_prompt,
            }
        )

    while len(slides) < slide_count:
        index = len(slides) + 1
        slides.append(
            {
                "title": f"Slide {index}",
                "bullets": [
                    f"Main idea {n} about {prompt}."
                    for n in range(1, 4)
                ],
                "image_prompt": f"Clean professional illustration about {prompt}, section {index}",
            }
        )

    return {"presentation_title": title, "slides": slides}


def build_slide_outline(
    client: InferenceClient,
    prompt: str,
    slide_count: int,
    text_model: str,
) -> dict[str, Any]:
    system_message = (
        "You create concise, high quality presentation outlines. "
        "Respond with valid JSON only. No markdown."
    )
    user_message = f"""
Topic: {prompt}

Create exactly {slide_count} slides and return this JSON shape:
{{
  "presentation_title": "string",
  "slides": [
    {{
      "title": "string",
      "bullets": ["string", "string", "string"],
      "image_prompt": "string"
    }}
  ]
}}

Rules:
- Bullets must be short and practical.
- image_prompt must describe a single visual concept suitable for a professional slide.
- Use clear business language.
"""

    try:
        response = client.chat.completions.create(
            model=text_model,
            messages=[
                {"role": "system", "content": system_message},
                {"role": "user", "content": user_message},
            ],
            max_tokens=1600,
            temperature=0.7,
        )
        content = response.choices[0].message.content or ""
        parsed = extract_json(content)
        return normalize_outline(parsed, prompt, slide_count)
    except Exception as chat_error:
        fallback_prompt = (
            f"{system_message}\n\n"
            f"{user_message}\n\n"
            "Return only JSON."
        )
        try:
            content = client.text_generation(
                model=text_model,
                prompt=fallback_prompt,
                max_new_tokens=1600,
                temperature=0.7,
            )
            parsed = extract_json(content)
            return normalize_outline(parsed, prompt, slide_count)
        except Exception as text_error:
            raise RuntimeError(
                "Could not generate slide outline with Hugging Face text APIs. "
                f"chat.completions error: {chat_error}; text_generation error: {text_error}"
            ) from text_error


def generate_slide_image(client: InferenceClient, prompt: str, image_model: str) -> io.BytesIO:
    image = client.text_to_image(
        prompt=prompt,
        model=image_model,
        width=1024,
        height=768,
    )
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    buffer.seek(0)
    return buffer


def render_presentation(
    outline: dict[str, Any],
    client: InferenceClient,
    output_path: Path,
    image_model: str,
) -> None:
    presentation = Presentation()

    title_slide = presentation.slides.add_slide(presentation.slide_layouts[0])
    title_slide.shapes.title.text = outline["presentation_title"]
    title_slide.placeholders[1].text = "Generated with Hugging Face models"

    for slide_data in outline["slides"]:
        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        slide.shapes.title.text = slide_data["title"]

        text_box = slide.shapes.add_textbox(
            Inches(0.6), Inches(1.3), Inches(5.3), Inches(5.6)
        )
        text_frame = text_box.text_frame
        text_frame.clear()

        for index, bullet in enumerate(slide_data["bullets"]):
            paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
            paragraph.text = bullet
            paragraph.level = 0
            paragraph.font.size = Pt(22 if index == 0 else 18)

        try:
            image_stream = generate_slide_image(
                client,
                slide_data["image_prompt"],
                image_model,
            )
            slide.shapes.add_picture(
                image_stream,
                Inches(6.0),
                Inches(1.3),
                width=Inches(6.8),
            )
        except Exception:
            placeholder = slide.shapes.add_textbox(
                Inches(6.2), Inches(2.8), Inches(6.2), Inches(1.4)
            )
            placeholder.text_frame.text = "Image could not be generated for this slide."

    presentation.save(output_path)


@app.get("/")
def index() -> str:
    text_model, image_model = get_runtime_models()
    return render_template(
        "index.html",
        text_model=text_model,
        image_model=image_model,
        min_slides=MIN_SLIDES,
        max_slides=MAX_SLIDES,
        default_slides=DEFAULT_SLIDE_COUNT,
    )


@app.route("/generate", methods=["POST", "OPTIONS"])
def generate() -> tuple[Any, int] | Any:
    if request.method == "OPTIONS":
        return "", 204

    prompt = (request.form.get("prompt") or "").strip()
    if not prompt:
        return jsonify({"error": "Please enter a prompt for your presentation."}), 400

    slide_count_raw = request.form.get("slide_count", str(DEFAULT_SLIDE_COUNT))
    try:
        slide_count = int(slide_count_raw)
    except ValueError:
        slide_count = DEFAULT_SLIDE_COUNT

    slide_count = max(MIN_SLIDES, min(MAX_SLIDES, slide_count))

    try:
        text_model, image_model = get_runtime_models()
        client = get_hf_client()
        outline = build_slide_outline(client, prompt, slide_count, text_model)

        file_id = str(uuid.uuid4())
        output_path = OUTPUT_DIR / f"{file_id}.pptx"
        render_presentation(outline, client, output_path, image_model)
    except Exception as exc:
        return jsonify({"error": f"Failed to generate presentation: {exc}"}), 500

    return jsonify(
        {
            "message": "Presentation ready.",
            "title": outline["presentation_title"],
            "download_url": f"/download/{file_id}",
        }
    )


@app.get("/download/<file_id>")
def download(file_id: str) -> Any:
    if not re.fullmatch(r"[0-9a-fA-F-]{36}", file_id):
        return jsonify({"error": "Invalid file id."}), 400

    file_path = OUTPUT_DIR / f"{file_id}.pptx"
    if not file_path.exists():
        return jsonify({"error": "Presentation not found."}), 404

    return send_file(
        file_path,
        as_attachment=True,
        download_name=f"presentation-{file_id[:8]}.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


@app.get("/healthz")
def healthz() -> Any:
    return jsonify({"status": "ok"}), 200


if __name__ == "__main__":
    debug_mode = os.getenv("FLASK_DEBUG", "0").lower() in ("1", "true", "yes")
    port = int(os.getenv("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=debug_mode)
