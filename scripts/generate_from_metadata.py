#!/usr/bin/env python3
"""
Generate PowerPoint from metadata using nanobanana image generation.

This script:
1. Loads extracted slide metadata JSON files
2. For each slide, sends template image + metadata to nanobanana API
3. Receives generated images from nanobanana
4. Compiles images into a new PowerPoint presentation

Usage:
    python scripts/generate_from_metadata.py \
        --metadata-dir output/extracted_slides \
        --output presentation_generated.pptx \
        --nanobanana-api-key YOUR_API_KEY
"""

import argparse
import sys
import os
import json
from pathlib import Path
from typing import Dict, List
import requests

# Add src to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from pptx import Presentation
from pptx.util import Inches, Pt


class NanobananaClient:
    """Client for nanobanana image generation API"""

    def __init__(self, api_key: str, api_url: str = None):
        """
        Initialize nanobanana client.

        Args:
            api_key: Your nanobanana API key
            api_url: API endpoint URL (if different from default)
        """
        self.api_key = api_key
        self.api_url = api_url or "https://api.nanobanana.io/v1/generate"

    def generate_image(
        self,
        template_image_path: str,
        metadata: Dict,
        output_path: str
    ) -> str:
        """
        Generate image using nanobanana API.

        Args:
            template_image_path: Path to template/reference image
            metadata: Slide metadata with nanobanana_context
            output_path: Where to save generated image

        Returns:
            Path to generated image
        """
        # Extract nanobanana context from metadata
        context = metadata.get('nanobanana_context', {})

        prompt = context.get('generation_prompt', 'Generate a professional slide')
        style_refs = context.get('style_references', [])
        required_elements = context.get('required_elements', [])

        # Build full prompt with context
        full_prompt = f"{prompt}\n\nStyle: {', '.join(style_refs)}\n"
        full_prompt += f"Required elements: {', '.join(required_elements)}"

        print(f"    Prompt: {prompt[:80]}...")

        # MOCK API CALL - Replace with actual nanobanana API
        # This is a placeholder showing how you would call the API
        """
        try:
            # Open template image
            with open(template_image_path, 'rb') as f:
                template_image = f.read()

            # Make API request
            response = requests.post(
                self.api_url,
                headers={
                    'Authorization': f'Bearer {self.api_key}',
                    'Content-Type': 'multipart/form-data'
                },
                files={
                    'template': template_image
                },
                data={
                    'prompt': full_prompt,
                    'style': ', '.join(style_refs),
                    'format': 'png'
                },
                timeout=60
            )

            response.raise_for_status()

            # Save generated image
            with open(output_path, 'wb') as f:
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
        """

        # FOR NOW: Just copy template image (since we don't have real nanobanana API)
        import shutil
        shutil.copy(template_image_path, output_path)
        print(f"    → Using template image (nanobanana integration pending)")
        return output_path


class PowerPointCompiler:
    """Compiles generated images into a PowerPoint presentation"""

    def __init__(self):
        """Initialize PowerPoint compiler"""
        pass

    def create_presentation_from_images(
        self,
        image_paths: List[str],
        metadata_list: List[Dict],
        output_path: str
    ) -> str:
        """
        Create PowerPoint from generated images.

        Args:
            image_paths: List of paths to generated images
            metadata_list: List of slide metadata dicts
            output_path: Where to save PowerPoint

        Returns:
            Path to generated PowerPoint
        """
        print(f"\nCompiling PowerPoint presentation...")

        # Create presentation
        prs = Presentation()

        # Set slide dimensions to match extracted slides
        if metadata_list and 'dimensions' in metadata_list[0]:
            dims = metadata_list[0]['dimensions']
            prs.slide_width = dims['width_emu']
            prs.slide_height = dims['height_emu']
        else:
            # Default to 16:9
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)

        # Add each image as a slide
        for i, (image_path, metadata) in enumerate(zip(image_paths, metadata_list)):
            if not os.path.exists(image_path):
                print(f"  ⚠ Image not found: {image_path}, skipping slide {i+1}")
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
                height=prs.slide_height
            )

            print(f"  Added slide {i+1}: {metadata.get('title', 'Untitled')}")

        # Save presentation
        prs.save(output_path)
        print(f"\n✓ PowerPoint saved: {output_path}")
        print(f"  Total slides: {len(prs.slides)}")

        return output_path


def load_metadata_files(metadata_dir: str) -> List[Dict]:
    """
    Load all slide metadata JSON files from directory.

    Args:
        metadata_dir: Directory containing metadata files

    Returns:
        List of metadata dicts, sorted by slide number
    """
    metadata_path = os.path.join(metadata_dir, 'metadata')

    if not os.path.exists(metadata_path):
        raise FileNotFoundError(f"Metadata directory not found: {metadata_path}")

    # Load all metadata files
    metadata_files = sorted([
        f for f in os.listdir(metadata_path)
        if f.endswith('_metadata.json')
    ])

    metadata_list = []
    for filename in metadata_files:
        filepath = os.path.join(metadata_path, filename)
        with open(filepath, 'r') as f:
            metadata = json.load(f)
            metadata_list.append(metadata)

    # Sort by slide number
    metadata_list.sort(key=lambda x: x.get('slide_number', 0))

    return metadata_list


def main():
    parser = argparse.ArgumentParser(
        description="Generate PowerPoint from metadata using nanobanana",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Generate with nanobanana API
  python scripts/generate_from_metadata.py \\
      --metadata-dir output/extracted_slides \\
      --output presentation_generated.pptx \\
      --nanobanana-api-key YOUR_KEY

  # Generate without API (uses template images as-is)
  python scripts/generate_from_metadata.py \\
      --metadata-dir output/extracted_slides \\
      --output presentation_generated.pptx \\
      --no-api

  # Generate specific slides only
  python scripts/generate_from_metadata.py \\
      --metadata-dir output/extracted_slides \\
      --output presentation_generated.pptx \\
      --slides "1,3,5"
        """
    )

    parser.add_argument(
        '--metadata-dir',
        required=True,
        help='Directory containing extracted metadata (output from extract_slides.py)'
    )

    parser.add_argument(
        '--output',
        default='presentation_generated.pptx',
        help='Output PowerPoint filename (default: presentation_generated.pptx)'
    )

    parser.add_argument(
        '--nanobanana-api-key',
        help='nanobanana API key for image generation'
    )

    parser.add_argument(
        '--nanobanana-url',
        help='Custom nanobanana API URL (optional)'
    )

    parser.add_argument(
        '--slides',
        help='Slide numbers to generate (e.g., "1,3,5" or "1-5"). Default: all slides'
    )

    parser.add_argument(
        '--no-api',
        action='store_true',
        help='Skip API calls, just compile template images into PowerPoint'
    )

    parser.add_argument(
        '--cache-dir',
        default='output/generated_images',
        help='Directory to cache generated images (default: output/generated_images)'
    )

    parser.add_argument(
        '--verbose',
        action='store_true',
        help='Verbose output'
    )

    args = parser.parse_args()

    # Validate inputs
    if not os.path.exists(args.metadata_dir):
        print(f"Error: Metadata directory not found: {args.metadata_dir}")
        sys.exit(1)

    if not args.no_api and not args.nanobanana_api_key:
        print("Warning: No API key provided. Using --no-api mode (template images only)")
        args.no_api = True

    # Create cache directory
    os.makedirs(args.cache_dir, exist_ok=True)

    print("="*60)
    print("PowerPoint Generation from Metadata")
    print("="*60)
    print(f"Metadata directory: {args.metadata_dir}")
    print(f"Output file: {args.output}")
    print(f"Mode: {'Template only' if args.no_api else 'nanobanana API'}")

    # Load metadata
    print(f"\nLoading metadata...")
    metadata_list = load_metadata_files(args.metadata_dir)
    print(f"  Found {len(metadata_list)} slides")

    # Filter slides if specified
    if args.slides:
        # Parse slide numbers
        slide_nums = []
        for part in args.slides.split(','):
            if '-' in part:
                start, end = part.split('-')
                slide_nums.extend(range(int(start), int(end) + 1))
            else:
                slide_nums.append(int(part))

        # Filter metadata
        metadata_list = [
            m for m in metadata_list
            if m['slide_number'] in slide_nums
        ]
        print(f"  Filtering to {len(metadata_list)} slides: {slide_nums}")

    # Initialize nanobanana client if not in no-api mode
    nanobanana = None
    if not args.no_api:
        nanobanana = NanobananaClient(
            args.nanobanana_api_key,
            args.nanobanana_url
        )

    # Generate images for each slide
    print(f"\nGenerating images...")
    generated_image_paths = []

    for i, metadata in enumerate(metadata_list):
        slide_id = metadata['slide_id']
        slide_num = metadata['slide_number']
        title = metadata.get('title', 'Untitled')

        print(f"  Slide {slide_num}: {title[:50]}")

        # Get template image path
        template_image = os.path.join(
            args.metadata_dir,
            'images',
            f"{slide_id}.png"
        )

        if not os.path.exists(template_image):
            print(f"    ✗ Template image not found: {template_image}")
            continue

        # Generate image
        output_image = os.path.join(
            args.cache_dir,
            f"{slide_id}_generated.png"
        )

        if args.no_api:
            # Just copy template image
            import shutil
            shutil.copy(template_image, output_image)
            print(f"    → Using template image")
        else:
            # Call nanobanana API
            nanobanana.generate_image(
                template_image,
                metadata,
                output_image
            )

        generated_image_paths.append(output_image)

    # Compile into PowerPoint
    compiler = PowerPointCompiler()
    compiler.create_presentation_from_images(
        generated_image_paths,
        metadata_list,
        args.output
    )

    print(f"\n{'='*60}")
    print(f"Generation complete!")
    print(f"{'='*60}")
    print(f"Output: {args.output}")
    print(f"Generated images cached in: {args.cache_dir}")

    print(f"\nNext steps:")
    print(f"1. Open {args.output} in PowerPoint")
    print(f"2. Review generated slides")
    if args.no_api:
        print(f"3. To use nanobanana API, run with --nanobanana-api-key YOUR_KEY")


if __name__ == "__main__":
    main()
