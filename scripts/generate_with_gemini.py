#!/usr/bin/env python3
"""
Generate PowerPoint from metadata using Gemini API.

Simple example script showing how to use extracted metadata
with Gemini API to generate new slide images.

Usage:
    python scripts/generate_with_gemini.py
"""

import os
import sys
import json
from pathlib import Path
from dotenv import load_dotenv

# Add src to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from pptx import Presentation
from pptx.util import Inches

# Load environment variables
load_dotenv()

# Import existing Gemini generator
from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator


def load_slide_metadata(metadata_dir: str):
    """Load all slide metadata files"""
    metadata_path = os.path.join(metadata_dir, 'metadata')

    metadata_files = sorted([
        f for f in os.listdir(metadata_path)
        if f.endswith('_metadata.json')
    ])

    metadata_list = []
    for filename in metadata_files:
        filepath = os.path.join(metadata_path, filename)
        with open(filepath, 'r') as f:
            metadata_list.append(json.load(f))

    # Sort by slide number
    metadata_list.sort(key=lambda x: x.get('slide_number', 0))

    return metadata_list


def generate_slides_with_gemini(metadata_dir: str, output_pptx: str):
    """Generate PowerPoint using Gemini API"""

    # Check for API key
    api_key = os.getenv('GEMINI_API_KEY')
    if not api_key:
        print("❌ Error: GEMINI_API_KEY not found in .env file")
        print("Please add: GEMINI_API_KEY=your_key_here to .env")
        sys.exit(1)

    print("="*60)
    print("PowerPoint Generation with Gemini API")
    print("="*60)
    print(f"Metadata directory: {metadata_dir}")
    print(f"Output file: {output_pptx}")
    print(f"API Key: {api_key[:8]}...{api_key[-4:]}")

    # Load metadata
    print(f"\n📂 Loading metadata...")
    metadata_list = load_slide_metadata(metadata_dir)
    print(f"   Found {len(metadata_list)} slides")

    # Initialize Gemini generator
    print(f"\n🤖 Initializing Gemini generator...")
    gemini = GeminiSlideGenerator()

    # Create output directory for generated images
    output_dir = 'output/gemini_generated'
    os.makedirs(output_dir, exist_ok=True)

    # Generate image for each slide
    print(f"\n🎨 Generating slides with Gemini API...")
    generated_images = []

    for i, metadata in enumerate(metadata_list):
        slide_id = metadata['slide_id']
        slide_num = metadata['slide_number']
        title = metadata.get('title', 'Untitled')[:50]

        print(f"\n  Slide {slide_num}: {title}")

        # Get template image path
        template_path = os.path.join(
            metadata_dir,
            'images',
            f"{slide_id}.png"
        )

        if not os.path.exists(template_path):
            print(f"    ⚠️  Template not found: {template_path}")
            continue

        # Output path for generated image
        output_path = os.path.join(output_dir, f"{slide_id}_generated.png")

        # Extract generation context from metadata
        context = metadata.get('nanobanana_context', {})
        prompt = context.get('generation_prompt', '')
        style_refs = context.get('style_references', [])

        print(f"    📝 Prompt: {prompt[:80]}...")
        print(f"    🎨 Style: {', '.join(style_refs)}")

        # Build full prompt with theme information
        theme = metadata.get('theme', {})
        colors = theme.get('color_palette', [])
        fonts = theme.get('fonts', [])

        full_prompt = f"{prompt}\n\n"
        full_prompt += f"Style references: {', '.join(style_refs)}\n"

        if colors:
            full_prompt += f"Color palette: {', '.join(colors)}\n"
        if fonts:
            full_prompt += f"Fonts: {', '.join(fonts)}\n"

        try:
            # Generate with Gemini
            print(f"    🔄 Generating with Gemini...")

            # Prepare layout metadata for Gemini
            # Convert our extracted zones to the format Gemini expects
            layout_metadata = {
                'id': slide_id,
                'description': title,
                'zones': metadata.get('zones', []),
                'generation_instructions': prompt
            }

            # Prepare data values
            # Extract actual text values from zones for Gemini
            data_values = {}
            for zone in metadata.get('zones', []):
                zone_id = zone.get('zone_id', '')
                content = zone.get('content', {})
                text = content.get('text', '')
                if text:
                    data_values[zone_id] = text

            # Call Gemini generator
            result = gemini.generate_slide(
                template_image_path=template_path,
                layout_metadata=layout_metadata,
                data_values=data_values,
                slide_id=slide_id,
                force_new=False  # Use cache if available
            )

            if result and os.path.exists(result):
                # Copy to our output directory
                import shutil
                shutil.copy(result, output_path)
                print(f"    ✅ Generated: {output_path}")
                generated_images.append(output_path)
            else:
                print(f"    ⚠️  Generation failed, using template")
                # Fallback to template
                import shutil
                shutil.copy(template_path, output_path)
                generated_images.append(output_path)

        except Exception as e:
            print(f"    ❌ Error: {str(e)}")
            print(f"    ⚠️  Using template as fallback")
            # Fallback to template
            import shutil
            shutil.copy(template_path, output_path)
            generated_images.append(output_path)

    # Compile into PowerPoint
    print(f"\n📊 Compiling PowerPoint presentation...")
    compile_powerpoint(generated_images, metadata_list, output_pptx)

    print(f"\n{'='*60}")
    print(f"✅ Generation complete!")
    print(f"{'='*60}")
    print(f"📁 Output: {output_pptx}")
    print(f"🖼️  Generated images: {output_dir}")
    print(f"\n💡 Next steps:")
    print(f"   1. Open {output_pptx} in PowerPoint")
    print(f"   2. Review generated slides")
    print(f"   3. Make any manual adjustments if needed")


def compile_powerpoint(image_paths: list, metadata_list: list, output_path: str):
    """Compile generated images into PowerPoint"""

    # Create presentation
    prs = Presentation()

    # Set dimensions from first slide metadata
    if metadata_list and 'dimensions' in metadata_list[0]:
        dims = metadata_list[0]['dimensions']
        prs.slide_width = dims['width_emu']
        prs.slide_height = dims['height_emu']
    else:
        # Default 16:9
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    # Add each image as a slide
    blank_layout = prs.slide_layouts[6]  # Blank layout

    for i, (image_path, metadata) in enumerate(zip(image_paths, metadata_list)):
        if not os.path.exists(image_path):
            print(f"  ⚠️  Skipping missing image: {image_path}")
            continue

        # Add blank slide
        slide = prs.slides.add_slide(blank_layout)

        # Add image filling entire slide
        slide.shapes.add_picture(
            image_path,
            left=0,
            top=0,
            width=prs.slide_width,
            height=prs.slide_height
        )

        title = metadata.get('title', 'Untitled')[:40]
        print(f"  ✓ Added slide {i+1}: {title}")

    # Save
    prs.save(output_path)
    print(f"\n✅ PowerPoint saved: {output_path}")
    print(f"   Total slides: {len(prs.slides)}")


def main():
    """Main function"""

    # Configuration
    METADATA_DIR = 'output/extracted_slides'
    OUTPUT_PPTX = 'report.pptx'

    # Check if metadata directory exists
    if not os.path.exists(METADATA_DIR):
        print(f"❌ Error: Metadata directory not found: {METADATA_DIR}")
        print(f"\nPlease run extraction first:")
        print(f'  python scripts/extract_slides.py \\')
        print(f'    --pptx "data/templates/template.pptx" \\')
        print(f'    --excel "data/raw_data.xlsx" \\')
        print(f'    --output {METADATA_DIR}')
        sys.exit(1)

    # Generate
    generate_slides_with_gemini(METADATA_DIR, OUTPUT_PPTX)


if __name__ == "__main__":
    main()
