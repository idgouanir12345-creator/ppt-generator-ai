# Hugging Face Prompt-to-PowerPoint Web App

This app lets you type a prompt in a browser, then it uses models from [huggingface.co](https://huggingface.co/) to:

1. create a slide outline,
2. generate images for each slide,
3. export everything as a `.pptx` file.

## 1) Setup

```bash
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## 2) Configure Hugging Face

Create a token at: <https://huggingface.co/settings/tokens>

Copy `.env.example` to `.env` and fill your token:

```bash
copy .env.example .env
```

Then edit `.env`:

```env
HF_TOKEN=hf_your_token_here
HF_TEXT_MODEL=Qwen/Qwen2.5-72B-Instruct
HF_IMAGE_MODEL=black-forest-labs/FLUX.1-schnell
```

You can change model names to any compatible text/image generation models on Hugging Face.

## 3) Run

```bash
.\.venv\Scripts\python.exe app.py
```

Open: <http://127.0.0.1:5000>

## Standalone .html frontend

You also have a pure HTML frontend at `index.html`.

- Keep Flask backend running (`py -3 app.py` or `.\.venv\Scripts\python.exe app.py`).
- Open `index.html` directly in your browser.
- Set `Backend URL` to `http://127.0.0.1:5000` (default) and generate.

## 4) Deploy publicly on Render

This repo includes `render.yaml` for one-click deployment.

1. Push this project to GitHub.
2. In Render dashboard, click **New +** -> **Blueprint**.
3. Connect your GitHub repo and deploy the detected blueprint.
4. In Render service env vars, set:
   - `HF_TOKEN` (required, secret)
   - optional: `HF_TEXT_MODEL`, `HF_IMAGE_MODEL`
5. Wait for deploy to finish, then open your Render URL.

Render will run the app with:

```bash
gunicorn --workers 2 --threads 4 --timeout 300 --bind 0.0.0.0:$PORT app:app
```

Health check endpoint:

```bash
/healthz
```

## 5) Quick local check (optional)

This verifies the server starts correctly:

```powershell
$proc = Start-Process -FilePath '.\.venv\Scripts\python.exe' -ArgumentList '-m','flask','--app','app','run','--no-debugger','--no-reload' -PassThru
Start-Sleep -Seconds 4
Invoke-WebRequest -Uri 'http://127.0.0.1:5000/' -UseBasicParsing
Stop-Process -Id $proc.Id -Force
```

## Notes

- Generated `.pptx` files are saved in the `generated/` folder.
- Some Hugging Face models require paid inference credits or permission.
- Generation time depends on model speed and your API quota.
- Public deployment without auth can consume your HF credits quickly.

## Troubleshooting

- If you see `WinError 10061` while calling Hugging Face, a bad proxy is likely set in your shell.
- This app auto-clears dummy proxy values like `127.0.0.1:9`.
- If needed, clear proxies manually before running:

```powershell
$env:HTTP_PROXY=""
$env:HTTPS_PROXY=""
$env:ALL_PROXY=""
$env:http_proxy=""
$env:https_proxy=""
$env:all_proxy=""
```

- If you see `401 Unauthorized`, your `HF_TOKEN` is invalid/placeholder. Generate a token at <https://huggingface.co/settings/tokens> and update `.env`.
