# PPT Builder System

Hybrid PowerPoint generator from media-coverage data. Combines `python-pptx` native rendering with Gemini-driven AI backgrounds.

## Features
- **Star schema data model** for media coverage data
- **Hybrid rendering**: native (`python-pptx`) for editable text/charts, AI (Gemini) for backgrounds
- **Streamlit UI** for previewing and customizing slides

## Setup

Requires Python 3.8+.

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### Environment

Copy `.env.example` to `.env` and add your Gemini API key.

```bash
cp .env.example .env
# edit .env, set GEMINI_API_KEY
```

Get a key at https://aistudio.google.com/apikey. **Never commit `.env`.**

### Data

Place input data at `data/raw_data.xlsx`. This file is gitignored — provide your own.

To generate sample/mock data:
```bash
python setup_mock_data.py
```

## Usage

CLI:
```bash
python main.py
```

Streamlit UI:
```bash
streamlit run streamlit_app.py
```

Output written to `output_presentation.pptx` (gitignored).

## Project structure

```
src/
  config.py            # config loader
  data/                # ingestion + schema
  extraction/          # slide/theme extractors
  engine/
    router.py          # presentation router
    renderers/         # native + AI renderers, Gemini integration
  ui/                  # Streamlit app
scripts/               # CLI utilities (extract, generate, verify)
tests/                 # pytest suite
data/
  templates/           # base PPTX + assets
  raw_data.xlsx        # input (gitignored)
slide_config.json      # slide structure / strategies
layout_manifest.json   # layout definitions
```

## Tests

```bash
pytest tests/
```

## Configuration

Edit `slide_config.json` for slide structure, rendering strategy, templates.

## Security

`.env`, `data/raw_data.xlsx`, `slide_context.json`, and generated `*.pptx` outputs are gitignored. If you fork this repo, do not commit client/proprietary data — extend `.gitignore` as needed.
