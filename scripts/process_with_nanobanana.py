#!/usr/bin/env python3
"""
Process PowerPoint slides with nanobanana API using JSON context.

This script:
1. Loads slide context from JSON file
2. Iterates through PPTX slides
3. Converts each slide to image
4. Uploads image + context to nanobanana API
5. Compiles generated images into new PPTX

Usage:
    python scripts/process_with_nanobanana.py \
        --pptx "path/to/file.pptx" \
        --context-json slide_context.json \
        --output output_nanobanana.pptx \
        --nanobanana-api-key YOUR_API_KEY
"""

import argparse
import sys
import os
import json
from pathlib import Path
from typing import Dict, List, Optional
import requests

# Add src to path for imports
sys.path.insert(0, str(Path(__file__).parent.parent))

from pptx import Presentation
from pptx.util import Inches

from src.extraction.slide_extractor import SlideExtractor
from src.engine.renderers.template_image_service import TemplateImageService


def format_slide_context(slide_data: dict) -> str:
    """
    Convert JSON slide data to formatted text prompt for image generation.

    Args:
        slide_data: Dictionary containing slide_number, slide_title, and data

    Returns:
        Formatted text prompt describing the slide content
    """
    title = slide_data.get("slide_title", "Untitled Slide")
    data = slide_data.get("data", {})

    prompt_parts = [f"Slide Title: {title}"]

    # Format data based on structure
    if isinstance(data, dict):
        # Handle simple key-value pairs
        if all(isinstance(v, (str, int, float)) for v in data.values()):
            prompt_parts.append("\nKey Metrics:")
            for key, value in data.items():
                # Convert snake_case to Title Case
                key_formatted = key.replace("_", " ").title()
                prompt_parts.append(f"  - {key_formatted}: {value}")

        # Handle nested structures
        else:
            prompt_parts.append("\nContent Details:")
            for key, value in data.items():
                key_formatted = key.replace("_", " ").title()

                if isinstance(value, dict):
                    prompt_parts.append(f"\n{key_formatted}:")
                    for sub_key, sub_value in value.items():
                        sub_key_formatted = sub_key.replace("_", " ").title()
                        if isinstance(sub_value, (str, int, float)):
                            prompt_parts.append(f"  - {sub_key_formatted}: {sub_value}")
                        elif isinstance(sub_value, list):
                            prompt_parts.append(f"  - {sub_key_formatted}:")
                            for item in sub_value[:5]:  # Limit to first 5 items
                                if isinstance(item, dict):
                                    item_str = ", ".join(
                                        [f"{k}: {v}" for k, v in item.items()]
                                    )
                                    prompt_parts.append(f"    • {item_str}")
                                else:
                                    prompt_parts.append(f"    • {item}")

                elif isinstance(value, list):
                    prompt_parts.append(f"\n{key_formatted}:")
                    for item in value[:10]:  # Limit to first 10 items
                        if isinstance(item, dict):
                            item_str = ", ".join([f"{k}: {v}" for k, v in item.items()])
                            prompt_parts.append(f"  - {item_str}")
                        else:
                            prompt_parts.append(f"  - {item}")

                elif isinstance(value, (str, int, float)):
                    prompt_parts.append(f"  - {key_formatted}: {value}")

    # Join all parts
    formatted_prompt = "\n".join(prompt_parts)

    return formatted_prompt


def load_json_context(context_json_path: str) -> Dict[int, dict]:
    """
    Load JSON context file and create slide_number -> context mapping.

    Args:
        context_json_path: Path to JSON context file

    Returns:
        Dictionary mapping slide_number (int) to slide context (dict)
    """
    if not os.path.exists(context_json_path):
        raise FileNotFoundError(f"Context JSON file not found: {context_json_path}")

    with open(context_json_path, "r", encoding="utf-8") as f:
        context_data = json.load(f)

    # Validate structure
    if "slide_contents" not in context_data:
        raise ValueError("JSON file must contain 'slide_contents' array")

    # Create mapping
    slide_context_map = {}
    for slide_content in context_data["slide_contents"]:
        slide_number = slide_content.get("slide_number")
        if slide_number is None:
            continue

        slide_context_map[slide_number] = slide_content

    return slide_context_map


class NanobananaClient:
    """Client for nanobanana image generation API"""

    def __init__(self, api_key: str, api_url: Optional[str] = None):
        """
        Initialize nanobanana client.

        Args:
            api_key: Your nanobanana API key
            api_url: API endpoint URL (if different from default)
        """
        self.api_key = api_key
        self.api_url = api_url or "https://api.nanobanana.io/v1/generate"

    def generate_image(
        self, template_image_path: str, context_prompt: str, output_path: str
    ) -> str:
        """
        Generate image using nanobanana API.

        Args:
            template_image_path: Path to template/reference image
            context_prompt: Formatted text prompt describing slide content
            output_path: Where to save generated image

        Returns:
            Path to generated image
        """
        print(f"    Prompt: {context_prompt[:100]}...")

        try:
            # Open template image
            with open(template_image_path, "rb") as f:
                template_image = f.read()

            # Make API request
            response = requests.post(
                self.api_url,
                headers={
                    "Authorization": f"Bearer {self.api_key}",
                },
                files={"template": template_image},
                data={"prompt": context_prompt, "format": "png"},
                timeout=60,
            )

            response.raise_for_status()

            # Save generated image
            with open(output_path, "wb") as f:
                f.write(response.content)

            print(f"    ✓ Generated: {output_path}")
            return output_path

        except requests.exceptions.RequestException as e:
            print(f"    ✗ API Error: {e}")
            # Fallback: copy template image
            import shutil

            shutil.copy(template_image_path, output_path)
            print(f"    → Using template image as fallback")
            return output_path


class PowerPointCompiler:
    """Compiles generated images into a PowerPoint presentation"""

    def __init__(self):
        """Initialize PowerPoint compiler"""
        pass

    def create_presentation_from_images(
        self,
        image_paths: List[str],
        slide_numbers: List[int],
        original_pptx_path: str,
        output_path: str,
    ) -> str:
        """
        Create PowerPoint from generated images.

        Args:
            image_paths: List of paths to generated images (in order)
            slide_numbers: List of slide numbers (for reference)
            original_pptx_path: Path to original PPTX (for dimensions)
            output_path: Where to save PowerPoint

        Returns:
            Path to generated PowerPoint
        """
        print(f"\nCompiling PowerPoint presentation...")

        # Create presentation
        prs = Presentation()

        # Set slide dimensions to match original
        try:
            original_prs = Presentation(original_pptx_path)
            prs.slide_width = original_prs.slide_width
            prs.slide_height = original_prs.slide_height
        except:
            # Default to 16:9
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)

        # Add each image as a slide
        for i, (image_path, slide_num) in enumerate(zip(image_paths, slide_numbers)):
            if not os.path.exists(image_path):
                print(f"  ⚠ Image not found: {image_path}, skipping slide {slide_num}")
                continue

            # Add blank slide
            blank_slide_layout = prs.slide_layouts[6]  # Blank layout
            slide = prs.slides.add_slide(blank_slide_layout)

            # Add image filling the entire slide
            slide.shapes.add_picture(
                image_path,
                left=0,
                top=0,
                width=prs.slide_width,
                height=prs.slide_height,
            )

            print(f"  Added slide {slide_num}")

        # Save presentation
        prs.save(output_path)
        print(f"\n✓ PowerPoint saved: {output_path}")
        print(f"  Total slides: {len(prs.slides)}")

        return output_path


def main():
    parser = argparse.ArgumentParser(
        description="Process PowerPoint slides with nanobanana API using JSON context",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Process with nanobanana API
  python scripts/process_with_nanobanana.py \\
      --pptx presentation.pptx \\
      --context-json slide_context.json \\
      --output output_nanobanana.pptx \\

  # Process without API (uses template images)
  python scripts/process_with_nanobanana.py \\
      --pptx presentation.pptx \\
      --context-json slide_context.json \\
      --output output_nanobanana.pptx \\
        """,
    )

    parser.add_argument("--pptx", required=True, help="Path to input PowerPoint file")

    parser.add_argument(
        "--context-json",
        default="slide_context.json",
        help="Path to JSON context file (default: slide_context.json)",
    )

    parser.add_argument(
        "--output",
        default="output_nanobanana.pptx",
        help="Output PowerPoint filename (default: output_nanobanana.pptx)",
    )

    parser.add_argument(
        "--cache-dir",
        default="output/nanobanana_generated",
        help="Directory for generated images (default: output/nanobanana_generated)",
    )

    parser.add_argument(
        "--no-api",
        action="store_true",
        help="Skip API calls, use template images (for testing)",
    )

    parser.add_argument("--verbose", action="store_true", help="Verbose output")

    args = parser.parse_args()

    # Validate inputs
    if not os.path.exists(args.pptx):
        print(f"Error: PowerPoint file not found: {args.pptx}")
        sys.exit(1)

    if not args.no_api and not args.nanobanana_api_key:
        print(
            "Warning: No API key provided. Using --no-api mode (template images only)"
        )
        args.no_api = True

    # Create cache directory
    os.makedirs(args.cache_dir, exist_ok=True)

    print("=" * 60)
    print("Nanobanana PowerPoint Processing")
    print("=" * 60)
    print(f"Input PPTX: {args.pptx}")
    print(f"Context JSON: {args.context_json}")
    print(f"Output file: {args.output}")
    print(f"Mode: {'Template only' if args.no_api else 'nanobanana API'}")

    # Load JSON context
    print(f"\nLoading context JSON...")
    try:
        slide_context_map = load_json_context(args.context_json)
        print(f"  ✓ Loaded context for {len(slide_context_map)} slides")
    except Exception as e:
        print(f"  ✗ Error loading context JSON: {e}")
        sys.exit(1)

    # Initialize services
    image_service = TemplateImageService()
    nanobanana = None
    if not args.no_api:
        nanobanana = NanobananaClient(args.nanobanana_api_key, args.nanobanana_url)

    # Process slides
    print(f"\nProcessing slides...")
    extractor = SlideExtractor(args.pptx)
    total_slides = len(extractor.presentation.slides)
    print(f"  Total slides in PPTX: {total_slides}")

    generated_image_paths = []
    slide_numbers = []

    for slide_idx in range(total_slides):
        slide_num = slide_idx + 1  # 1-indexed
        print(f"\n  Slide {slide_num}/{total_slides}:")

        # Get context for this slide
        slide_context = slide_context_map.get(slide_num)
        if not slide_context:
            print(f"    ⚠ No context found for slide {slide_num}, skipping")
            continue

        slide_title = slide_context.get("slide_title", "Untitled")
        print(f"    Title: {slide_title}")

        # Convert slide to image
        template_image_path = os.path.join(
            args.cache_dir, f"slide_{slide_num:03d}_template.png"
        )
        try:
            image_service.convert_actual_slide_to_image(
                args.pptx, slide_idx, template_image_path
            )
        except Exception as e:
            print(f"    ✗ Error converting slide to image: {e}")
            continue

        # Format context as prompt
        context_prompt = format_slide_context(slide_context)
        if args.verbose:
            print(f"    Context prompt:\n{context_prompt[:200]}...")

        # Generate image with nanobanana
        generated_image_path = os.path.join(
            args.cache_dir, f"slide_{slide_num:03d}_generated.png"
        )

        if args.no_api:
            # Just copy template image
            import shutil

            shutil.copy(template_image_path, generated_image_path)
            print(f"    → Using template image (no-api mode)")
        else:
            # Call nanobanana API
            nanobanana.generate_image(
                template_image_path, context_prompt, generated_image_path
            )

        generated_image_paths.append(generated_image_path)
        slide_numbers.append(slide_num)

    # Compile into PowerPoint
    if generated_image_paths:
        compiler = PowerPointCompiler()
        compiler.create_presentation_from_images(
            generated_image_paths, slide_numbers, args.pptx, args.output
        )
    else:
        print("\n✗ No slides were processed successfully")
        sys.exit(1)

    print(f"\n{'=' * 60}")
    print(f"Processing complete!")
    print(f"{'=' * 60}")
    print(f"Output: {args.output}")
    print(f"Generated images cached in: {args.cache_dir}")
    print(f"Processed {len(generated_image_paths)} slides")


if __name__ == "__main__":
    main()
