# PowerPoint Automation Workflow Guide

Complete workflow for extracting metadata from PowerPoint slides, generating images with nanobanana, and creating new presentations.

## Overview

```
┌─────────────────┐
│  Original PPT   │
│  + Excel Data   │
└────────┬────────┘
         │
         ▼
┌─────────────────────────────┐
│  1. EXTRACTION              │
│  scripts/extract_slides.py  │
└────────┬────────────────────┘
         │
         ▼
┌─────────────────────────────┐
│  Metadata JSON + Images     │
│  output/extracted_slides/   │
└────────┬────────────────────┘
         │
         ▼
┌─────────────────────────────┐
│  2. IMAGE GENERATION        │
│  nanobanana API             │
│  (or Gemini API)            │
└────────┬────────────────────┘
         │
         ▼
┌─────────────────────────────┐
│  Generated Images           │
│  output/generated_images/   │
└────────┬────────────────────┘
         │
         ▼
┌─────────────────────────────┐
│  3. COMPILATION             │
│  scripts/generate_from_     │
│  metadata.py                │
└────────┬────────────────────┘
         │
         ▼
┌─────────────────┐
│  New PPT Report │
└─────────────────┘
```

---

## Step 1: Extract Metadata from PowerPoint

Extract metadata, images, and data bindings from your existing PowerPoint template.

### Command

```bash
source venv/bin/activate

python scripts/extract_slides.py \
  --pptx "data/templates/template.pptx" \
  --excel "data/raw_data.xlsx" \
  --output output/extracted_slides \
  --verbose
```

### Output

Creates directory structure:
```
output/extracted_slides/
├── manifest.json              # Overview of all slides
├── metadata/
│   ├── slide_001_metadata.json
│   ├── slide_002_metadata.json
│   └── ...                    # One JSON per slide
└── images/
    ├── slide_001.png          # Template images
    ├── slide_002.png
    └── ...
```

### Key Metadata Fields

Each `slide_XXX_metadata.json` contains:
```json
{
  "slide_id": "slide_003",
  "slide_number": 3,
  "title": "Key Metrics Dashboard",
  "theme": {
    "color_palette": ["#021858", "#039582", "#EF493B"],
    "fonts": ["Helvetica"],
    "dimensions": {
      "width_px": 1280,
      "height_px": 720,
      "aspect_ratio": "16:9"
    }
  },
  "zones": [
    {
      "zone_id": "kpi_mentions",
      "coordinates": {"x": 0.2176, "y": 0.2428, "w": 0.2227, "h": 0.1282},
      "content": {"text": "378"},
      "data_binding": {
        "source": "excel",
        "field": "total_mentions",
        "calculation": "COUNT(Headline)"
      }
    }
  ],
  "nanobanana_context": {
    "generation_prompt": "Create a professional KPI dashboard with 4 metrics...",
    "style_references": ["corporate dashboard", "KPI cards"],
    "required_elements": ["4 KPI values", "4 labels", "Clean grid layout"]
  }
}
```

---

## Step 2: Generate Images with nanobanana

Use the extracted metadata to generate new slide images via nanobanana API.

### Option A: Using generate_from_metadata.py Script

**With nanobanana API:**
```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output presentation_generated.pptx \
  --nanobanana-api-key YOUR_API_KEY
```

**Without API (testing mode - uses template images):**
```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output presentation_generated.pptx \
  --no-api
```

**Generate specific slides only:**
```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output presentation_generated.pptx \
  --slides "1,3,5,7"
```

### Option B: Manual nanobanana Integration

If you're calling nanobanana directly from your own code:

```python
import json
import requests

# Load metadata
with open('output/extracted_slides/metadata/slide_003_metadata.json') as f:
    metadata = json.load(f)

# Extract nanobanana context
context = metadata['nanobanana_context']
prompt = context['generation_prompt']
style_refs = ', '.join(context['style_references'])

# Load template image
with open('output/extracted_slides/images/slide_003.png', 'rb') as f:
    template_image = f.read()

# Call nanobanana API
response = requests.post(
    'https://api.nanobanana.io/v1/generate',  # Replace with actual URL
    headers={'Authorization': f'Bearer {YOUR_API_KEY}'},
    files={'template': template_image},
    data={
        'prompt': prompt,
        'style': style_refs,
        'format': 'png'
    }
)

# Save generated image
with open('output/generated_images/slide_003_generated.png', 'wb') as f:
    f.write(response.content)
```

### Option C: Using Existing Gemini Integration

Your project already has Gemini API integration. Use it instead of nanobanana:

```bash
# Use existing automation system
python main.py
```

Or integrate with existing Gemini renderer:
```python
from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

generator = GeminiSlideGenerator()

# Load metadata
with open('output/extracted_slides/metadata/slide_003_metadata.json') as f:
    metadata = json.load(f)

# Generate with Gemini
generated_image = generator.generate_slide(
    template_image_path='output/extracted_slides/images/slide_003.png',
    metadata=metadata,
    output_path='output/generated_images/slide_003_generated.png'
)
```

---

## Step 3: Compile Generated Images into PowerPoint

Once you have generated images, compile them into a new PowerPoint presentation.

### Automatic Compilation

The `generate_from_metadata.py` script automatically compiles images:

```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output presentation_generated.pptx \
  --nanobanana-api-key YOUR_KEY
```

Output: `presentation_generated.pptx` with generated slides

### Manual Compilation

If you generated images separately, compile them manually:

```python
from pptx import Presentation
from pptx.util import Inches

# Create presentation
prs = Presentation()
prs.slide_width = Inches(13.333)  # 16:9
prs.slide_height = Inches(7.5)

# Add each image as a slide
image_files = [
    'output/generated_images/slide_001_generated.png',
    'output/generated_images/slide_002_generated.png',
    # ... more images
]

for image_path in image_files:
    # Add blank slide
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Add image filling entire slide
    slide.shapes.add_picture(
        image_path,
        left=0,
        top=0,
        width=prs.slide_width,
        height=prs.slide_height
    )

# Save
prs.save('presentation_generated.pptx')
```

---

## Complete End-to-End Example

### Scenario: Generate Monthly Report

You have:
- Template PowerPoint with placeholders
- Excel with monthly data
- nanobanana API key

**Step 1: Extract**
```bash
python scripts/extract_slides.py \
  --pptx "data/templates/template.pptx" \
  --excel "data/raw_data.xlsx" \
  --output output/extraction
```

**Step 2: Generate + Compile**
```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extraction \
  --output "report.pptx" \
  --nanobanana-api-key YOUR_KEY
```

**Step 3: Review**
```bash
open "report.pptx"
```

Done! You now have a new report with AI-generated slides based on your template and data.

---

## Advanced Usage

### Updating Data Dynamically

If you want to change the data without re-extracting:

1. **Edit metadata JSON files** to update values:
```bash
# Edit slide_003_metadata.json
# Change zone content from "378" to "425"
```

2. **Regenerate** with updated metadata:
```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output updated_report.pptx
```

### Batch Processing Multiple Reports

```bash
# Extract once
python scripts/extract_slides.py \
  --pptx "template.pptx" \
  --output output/template_metadata \
  --no-images

# Generate January report
python scripts/generate_from_metadata.py \
  --metadata-dir output/template_metadata \
  --excel "data_january.xlsx" \
  --output "Report_January.pptx"

# Generate February report
python scripts/generate_from_metadata.py \
  --metadata-dir output/template_metadata \
  --excel "data_february.xlsx" \
  --output "Report_February.pptx"
```

### Custom Image Generation

Implement your own generator:

```python
class CustomImageGenerator:
    def generate(self, template_path, metadata, output_path):
        # Your custom logic here
        # Could be: Stable Diffusion, DALL-E, Midjourney, etc.
        pass

# Use it
generator = CustomImageGenerator()
generator.generate(
    'output/extracted_slides/images/slide_003.png',
    metadata,
    'output/custom/slide_003.png'
)
```

---

## Troubleshooting

### Error: "Metadata directory not found"
- Make sure you ran `extract_slides.py` first
- Check the path specified in `--metadata-dir`

### Error: "nanobanana API key required"
- Either provide `--nanobanana-api-key YOUR_KEY`
- Or use `--no-api` to skip API calls (testing mode)

### Images look wrong in generated PowerPoint
- Check slide dimensions in metadata match PowerPoint
- Ensure generated images are 1280x720 (16:9) or appropriate size
- Verify image files exist in cache directory

### How to use different AI image generators?

Replace the `NanobananaClient` class in `generate_from_metadata.py`:
- For Gemini: Use existing `GeminiSlideGenerator`
- For Stable Diffusion: Integrate with SD API
- For DALL-E: Use OpenAI API
- For Midjourney: Use Midjourney API

---

## File Reference

### Scripts
- `scripts/extract_slides.py` - Extract metadata from PowerPoint
- `scripts/generate_from_metadata.py` - Generate images + compile PowerPoint
- `main.py` - Existing Gemini-based automation

### Key Modules
- `src/extraction/slide_extractor.py` - Core extraction logic
- `src/extraction/metadata_builder.py` - JSON schema builder
- `src/engine/renderers/gemini_slide_generator.py` - Existing Gemini generator
- `src/engine/renderers/template_image_service.py` - Image conversion

### Output Directories
- `output/extracted_slides/` - Extracted metadata + template images
- `output/generated_images/` - AI-generated slide images
- `output/*.pptx` - Final PowerPoint presentations

---

## API Integration Examples

### nanobanana API (Placeholder)
```python
# This is a placeholder - replace with actual nanobanana API
import requests

response = requests.post(
    'https://api.nanobanana.io/v1/generate',
    headers={'Authorization': f'Bearer {api_key}'},
    files={'template': template_image},
    data={'prompt': prompt, 'style': style}
)
```

### Existing Gemini API
```python
from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

generator = GeminiSlideGenerator()
generated_path = generator.generate_slide(
    template_image_path='template.png',
    metadata=metadata,
    output_path='output.png'
)
```

---

## Next Steps

1. **Extract your template**: Run `extract_slides.py` on your PowerPoint
2. **Review metadata**: Check `output/extracted_slides/metadata/` files
3. **Test without API**: Run with `--no-api` flag first
4. **Integrate nanobanana**: Add your API key and test generation
5. **Automate**: Create cron jobs or scheduled tasks for regular reports
