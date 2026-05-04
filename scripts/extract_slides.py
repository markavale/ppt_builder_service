#!/usr/bin/env python3
"""
Standalone script for extracting PowerPoint slide metadata and images.

Usage:
    python scripts/extract_slides.py --pptx "path/to/file.pptx" [OPTIONS]

Options:
    --pptx PATH          Path to PowerPoint file (required)
    --excel PATH         Path to Excel data file (optional)
    --output DIR         Output directory (default: output/extracted_slides)
    --slides RANGE       Slide range to extract (e.g., "1-5" or "3,5,7")
    --no-images          Skip image generation
    --single-json        Output single JSON with all slides
    --verbose            Verbose output
"""

import argparse
import sys
import os
from pathlib import Path
import json

# Add src to path for imports
sys.path.insert(0, str(Path(__file__).parent.parent))

from src.extraction.slide_extractor import SlideExtractor
from src.extraction.theme_analyzer import ThemeAnalyzer
from src.extraction.data_mapper import DataMapper
from src.extraction.metadata_builder import MetadataBuilder
from src.engine.renderers.template_image_service import TemplateImageService


def parse_slide_range(range_str: str, total_slides: int) -> list:
    """
    Parse slide range string like '1-5' or '3,5,7' into list of indices.

    Args:
        range_str: Range string
        total_slides: Total number of slides

    Returns:
        List of 0-based slide indices
    """
    indices = []

    # Split by comma
    parts = range_str.split(',')

    for part in parts:
        part = part.strip()

        # Check if range (e.g., "1-5")
        if '-' in part:
            start, end = part.split('-')
            start_idx = int(start) - 1  # Convert to 0-based
            end_idx = int(end) - 1

            # Validate range
            if start_idx < 0 or end_idx >= total_slides:
                raise ValueError(f"Slide range {part} out of bounds (1-{total_slides})")

            indices.extend(range(start_idx, end_idx + 1))
        else:
            # Single slide number
            slide_num = int(part)
            slide_idx = slide_num - 1  # Convert to 0-based

            if slide_idx < 0 or slide_idx >= total_slides:
                raise ValueError(f"Slide {slide_num} out of bounds (1-{total_slides})")

            indices.append(slide_idx)

    # Remove duplicates and sort
    return sorted(list(set(indices)))


def main():
    parser = argparse.ArgumentParser(
        description="Extract PowerPoint slide metadata and images for nanobanana",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Extract all slides with images
  python scripts/extract_slides.py --pptx presentation.pptx

  # Extract with Excel data mapping
  python scripts/extract_slides.py --pptx presentation.pptx --excel data.xlsx

  # Extract specific slides only
  python scripts/extract_slides.py --pptx presentation.pptx --slides "3,5,7"

  # Extract slide range
  python scripts/extract_slides.py --pptx presentation.pptx --slides "1-5"

  # Skip image generation
  python scripts/extract_slides.py --pptx presentation.pptx --no-images

  # Single JSON output
  python scripts/extract_slides.py --pptx presentation.pptx --single-json
        """
    )

    parser.add_argument(
        '--pptx',
        required=True,
        help='Path to PowerPoint file'
    )

    parser.add_argument(
        '--excel',
        help='Path to Excel data file (optional)'
    )

    parser.add_argument(
        '--output',
        default='output/extracted_slides',
        help='Output directory (default: output/extracted_slides)'
    )

    parser.add_argument(
        '--slides',
        help='Slide range to extract (e.g., "1-5" or "3,5,7"). Default: all slides'
    )

    parser.add_argument(
        '--no-images',
        action='store_true',
        help='Skip image generation'
    )

    parser.add_argument(
        '--single-json',
        action='store_true',
        help='Output single JSON with all slides instead of per-slide files'
    )

    parser.add_argument(
        '--verbose',
        action='store_true',
        help='Verbose output'
    )

    args = parser.parse_args()

    # Validate inputs
    if not os.path.exists(args.pptx):
        print(f"Error: PowerPoint file not found: {args.pptx}")
        sys.exit(1)

    if args.excel and not os.path.exists(args.excel):
        print(f"Error: Excel file not found: {args.excel}")
        sys.exit(1)

    # Initialize components
    if args.verbose:
        print(f"Initializing extractors...")

    extractor = SlideExtractor(args.pptx)
    theme_analyzer = ThemeAnalyzer()
    data_mapper = DataMapper(args.excel) if args.excel else None
    metadata_builder = MetadataBuilder()
    image_service = TemplateImageService() if not args.no_images else None

    # Get presentation info
    total_slides = len(extractor.presentation.slides)
    print(f"PowerPoint file: {args.pptx}")
    print(f"Total slides: {total_slides}")

    if args.excel:
        print(f"Excel file: {args.excel}")

    # Determine which slides to extract
    if args.slides:
        try:
            slide_indices = parse_slide_range(args.slides, total_slides)
            print(f"Extracting slides: {[i+1 for i in slide_indices]}")
        except ValueError as e:
            print(f"Error parsing slide range: {e}")
            sys.exit(1)
    else:
        slide_indices = list(range(total_slides))
        print(f"Extracting all slides")

    # Extract global theme
    if args.verbose:
        print("Extracting global theme...")
    global_theme = theme_analyzer.extract_theme(extractor.presentation)

    # Create output directories
    os.makedirs(args.output, exist_ok=True)
    if not args.single_json:
        os.makedirs(os.path.join(args.output, 'metadata'), exist_ok=True)
    if not args.no_images:
        os.makedirs(os.path.join(args.output, 'images'), exist_ok=True)

    # Extract slides
    print(f"\nExtracting metadata...")
    extracted_slides = []

    for idx in slide_indices:
        slide_num = idx + 1
        print(f"  Processing slide {slide_num}...", end='')

        try:
            # Extract slide metadata
            slide_meta = extractor.extract_slide(idx)
            slide = extractor.presentation.slides[idx]

            # Extract slide-specific theme
            slide_theme = theme_analyzer.extract_slide_theme(slide, extractor.presentation)

            # Combine with global theme
            full_theme = {**global_theme, **slide_theme}

            # Infer data bindings if Excel provided
            data_bindings = {}
            if data_mapper:
                data_bindings = data_mapper.infer_data_bindings(
                    slide_meta,
                    slide_meta.zones
                )

            # Build JSON
            slide_json = metadata_builder.build_slide_json(
                slide_meta,
                full_theme,
                slide_meta.zones,
                data_bindings,
                os.path.basename(args.pptx)
            )

            extracted_slides.append((slide_meta, slide_json))

            # Save per-slide JSON if not single-json mode
            if not args.single_json:
                json_path = os.path.join(
                    args.output,
                    'metadata',
                    f"{slide_meta.slide_id}_metadata.json"
                )
                metadata_builder.save_json(slide_json, json_path)

            # Generate image if requested
            if not args.no_images and image_service:
                image_path = os.path.join(
                    args.output,
                    'images',
                    f"{slide_meta.slide_id}.png"
                )
                image_service.convert_actual_slide_to_image(
                    args.pptx,
                    idx,
                    image_path
                )

            print(" ✓")

        except Exception as e:
            print(f" ✗ Error: {e}")
            if args.verbose:
                import traceback
                traceback.print_exc()

    # Save single JSON if requested
    if args.single_json:
        all_slides_json = {
            'slides': [slide_json for _, slide_json in extracted_slides],
            'theme': global_theme,
            'source': {
                'powerpoint_file': os.path.basename(args.pptx),
                'excel_file': os.path.basename(args.excel) if args.excel else None,
                'total_slides': total_slides,
                'extracted_slides': len(extracted_slides)
            }
        }

        single_json_path = os.path.join(args.output, 'complete_metadata.json')
        metadata_builder.save_json(all_slides_json, single_json_path)
        print(f"\nSaved complete metadata: {single_json_path}")

    # Generate manifest
    if not args.single_json:
        print("\nGenerating manifest...")
        all_slide_metas = [slide_meta for slide_meta, _ in extracted_slides]
        manifest = metadata_builder.build_manifest_json(
            all_slide_metas,
            os.path.basename(args.pptx),
            os.path.basename(args.excel) if args.excel else None,
            global_theme
        )

        manifest_path = os.path.join(args.output, 'manifest.json')
        metadata_builder.save_json(manifest, manifest_path)
        print(f"Saved manifest: {manifest_path}")

    # Summary
    print(f"\n{'='*60}")
    print(f"Extraction complete!")
    print(f"{'='*60}")
    print(f"Output directory: {args.output}")
    print(f"Slides extracted: {len(extracted_slides)}")

    if not args.no_images:
        print(f"Images generated: {len(extracted_slides)}")

    if not args.single_json:
        print(f"Metadata files: {len(extracted_slides)}")
        print(f"Manifest: manifest.json")
    else:
        print(f"Single JSON: complete_metadata.json")

    print(f"\nNext steps:")
    print(f"1. Review metadata in {args.output}")
    print(f"2. Upload images to nanobanana with corresponding metadata")
    print(f"3. Use 'nanobanana_context' section for generation prompts")


if __name__ == "__main__":
    main()
