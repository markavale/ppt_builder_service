# Generate PowerPoint with Gemini API

Simple script to generate PowerPoint presentations using extracted metadata and Gemini API.

## Setup

1. **Ensure GEMINI_API_KEY is in .env file**
   ```bash
   # Check if .env exists
   cat .env

   # Should contain:
   # GEMINI_API_KEY=your_api_key_here
   ```

2. **Activate virtual environment**
   ```bash
   source venv/bin/activate
   ```

## Usage

### Step 1: Extract Metadata (if not done already)

```bash
python scripts/extract_slides.py \
  --pptx "data/templates/template.pptx" \
  --excel "data/raw_data.xlsx" \
  --output output/extracted_slides
```

### Step 2: Generate with Gemini

```bash
python scripts/generate_with_gemini.py
```

**That's it!** The script will:
- ✅ Load metadata from `output/extracted_slides/`
- ✅ Use your GEMINI_API_KEY from `.env`
- ✅ Generate images using Gemini API
- ✅ Compile into `report.pptx`

## Output

```
report.pptx  # Final PowerPoint
output/gemini_generated/          # Cached generated images
```

## What the Script Does

```python
# 1. Loads extracted metadata
metadata = load_slide_metadata('output/extracted_slides')

# 2. For each slide:
#    - Reads template image
#    - Reads nanobanana_context (prompt, style, elements)
#    - Calls Gemini API with template + metadata
#    - Saves generated image

# 3. Compiles all images into PowerPoint
compile_powerpoint(images, metadata, 'output.pptx')
```

## Customization

### Change Input/Output

Edit these lines in `generate_with_gemini.py`:

```python
# Line ~195
METADATA_DIR = 'output/extracted_slides'  # Input directory
OUTPUT_PPTX = 'report.pptx'  # Output file
```

### Generate Specific Slides Only

Modify the script to filter slides:

```python
# After loading metadata, add:
metadata_list = [m for m in metadata_list if m['slide_number'] in [1, 3, 5]]
```

### Change Gemini Model

Edit `src/engine/renderers/gemini_slide_generator.py` line 27:

```python
self.model_name = "gemini-1.5-pro"  # Or other model
```

## Troubleshooting

### Error: "GEMINI_API_KEY not found"

**Solution:** Add API key to `.env` file:
```bash
echo "GEMINI_API_KEY=your_key_here" >> .env
```

### Error: "Metadata directory not found"

**Solution:** Run extraction first:
```bash
python scripts/extract_slides.py --pptx "your-file.pptx" --output output/extracted_slides
```

### API Rate Limits

If you hit rate limits, the script will automatically:
- Use cached images (if available)
- Fall back to template images
- Continue processing remaining slides

### Generated Images Look Wrong

Gemini API might need better prompts. Edit the metadata JSON files:

```json
{
  "nanobanana_context": {
    "generation_prompt": "Your custom prompt here...",
    "style_references": ["specific", "style", "keywords"]
  }
}
```

Then run the script again with `force_new=True` in line 157.

## Example Output

```
============================================================
PowerPoint Generation with Gemini API
============================================================
Metadata directory: output/extracted_slides
Output file: report.pptx
API Key: AIza...XXXX

📂 Loading metadata...
   Found 10 slides

🤖 Initializing Gemini generator...

🎨 Generating slides with Gemini API...

  Slide 1: January 2025
    📝 Prompt: Create a clean title slide with centered heading...
    🎨 Style: professional presentation, corporate style
    🔄 Generating with Gemini...
    ✅ Generated: output/gemini_generated/slide_001_generated.png

  Slide 3: 378
    📝 Prompt: Create a professional KPI dashboard with 4 metrics...
    🎨 Style: corporate dashboard, KPI cards
    🔄 Generating with Gemini...
    ✅ Generated: output/gemini_generated/slide_003_generated.png

  ...

📊 Compiling PowerPoint presentation...
  ✓ Added slide 1: January 2025
  ✓ Added slide 2: Untitled Slide
  ✓ Added slide 3: 378
  ...

✅ PowerPoint saved: report.pptx
   Total slides: 10

============================================================
✅ Generation complete!
============================================================
📁 Output: report.pptx
🖼️  Generated images: output/gemini_generated

💡 Next steps:
   1. Open report.pptx in PowerPoint
   2. Review generated slides
   3. Make any manual adjustments if needed
```

## Advanced: Using with nanobanana Instead

If you want to use nanobanana instead of Gemini:

```bash
python scripts/generate_from_metadata.py \
  --metadata-dir output/extracted_slides \
  --output report.pptx \
  --nanobanana-api-key YOUR_KEY
```

See `WORKFLOW_GUIDE.md` for more details.
