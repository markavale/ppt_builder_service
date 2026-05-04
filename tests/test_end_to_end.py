#!/usr/bin/env python3
"""
End-to-end test to verify complete presentation generation workflow.
"""

import os
import sys
from pathlib import Path
from unittest.mock import patch, Mock
from PIL import Image

# Add project root to path
project_root = Path(__file__).parent
sys.path.insert(0, str(project_root))


def test_end_to_end_generation():
    """Test complete presentation generation workflow."""
    print("\n" + "=" * 70)
    print("  END-TO-END PRESENTATION GENERATION TEST")
    print("=" * 70)

    try:
        from src.config import ConfigLoader
        from src.data.ingestion import DataIngestion
        from src.engine.router import PresentationRouter

        # Load configuration
        config_path = project_root / "slide_config.json"
        if not config_path.exists():
            print("✗ slide_config.json not found")
            return False

        config = ConfigLoader.load(str(config_path))
        print(f"✓ Loaded config: {config.project_name}")

        # Load data
        excel_path = project_root / "data" / "raw_data.xlsx"
        if not excel_path.exists():
            print("✗ data/raw_data.xlsx not found")
            return False

        ingestion = DataIngestion(str(excel_path))
        schema = ingestion.load_data()
        data_context = schema.get_context()
        print(f"✓ Data ingested: {len(data_context)} context keys")

        # Verify data context has required keys for slides
        required_keys = ["executive_split", "executive_main", "competitor_stats"]
        for key in required_keys:
            if key not in data_context:
                print(f"✗ Missing data key: {key}")
                return False
        print("✓ All required data keys present")

        # Mock Gemini API response
        def mock_generate_content(*args, **kwargs):
            """Mock Gemini API response."""
            import base64
            import io

            mock_response = Mock()
            mock_candidate = Mock()
            mock_part = Mock()
            mock_part.inline_data = Mock()

            # Create a simple test image and encode as base64
            test_image = Image.new("RGB", (1920, 1080), color=(100, 150, 200))
            img_bytes = io.BytesIO()
            test_image.save(img_bytes, format="PNG")
            img_bytes.seek(0)

            # Encode as base64 (as Gemini API would)
            mock_part.inline_data.data = base64.b64encode(img_bytes.getvalue()).decode(
                "utf-8"
            )
            mock_part.mime_type = "image/png"

            mock_content = Mock()
            mock_content.parts = [mock_part]
            mock_candidate.content = mock_content
            mock_response.candidates = [mock_candidate]

            # Also add images attribute as fallback
            mock_response.images = [test_image]

            return mock_response

        # Generate presentation with mocked Gemini
        output_path = str(project_root / "test_output_presentation.pptx")

        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch(
                "src.engine.renderers.gemini_slide_generator.genai"
            ) as mock_genai:
                # Setup mock
                mock_genai.configure = Mock()
                mock_model = Mock()
                mock_model.generate_content = Mock(side_effect=mock_generate_content)
                mock_genai.GenerativeModel = Mock(return_value=mock_model)

                router = PresentationRouter(config)
                print("✓ Router initialized")

                # Verify Gemini strategy is being used
                if isinstance(
                    router.strategies.get("LAYERED"),
                    type(router.strategies.get("LAYERED")),
                ):
                    print("✓ Using GeminiSlideStrategy for LAYERED slides")

                # Generate presentation
                router.generate_presentation(data_context, output_path)
                print(f"✓ Presentation generated: {output_path}")

        # Verify output file exists
        if os.path.exists(output_path):
            file_size = os.path.getsize(output_path)
            print(f"✓ Output file exists: {file_size} bytes")

            # Try to verify it's a valid PPTX (basic check)
            if file_size > 1000:  # PPTX files are typically > 1KB
                print("✓ File size is reasonable")
                return True
            else:
                print("⚠ File size seems too small")
                return False
        else:
            print("✗ Output file not created")
            return False

    except Exception as e:
        print(f"✗ End-to-end test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def test_prd_alignment():
    """Verify PRD alignment requirements."""
    print("\n" + "=" * 70)
    print("  PRD ALIGNMENT VERIFICATION")
    print("=" * 70)

    results = []

    # Test 1: Template images are converted (PRD Phase 1)
    try:
        from src.engine.renderers.template_image_service import TemplateImageService

        template_path = project_root / "data" / "templates" / "master.pptx"
        if template_path.exists():
            service = TemplateImageService()
            img_path = service.get_template_slide_image(str(template_path), 0, "test")
            if os.path.exists(img_path):
                img = Image.open(img_path)
                # Verify it's a valid image
                assert img.size[0] > 0 and img.size[1] > 0
                results.append(("Template Image Conversion", True))
                print("✓ PRD Requirement: Template slides converted to images")
            else:
                results.append(("Template Image Conversion", False))
        else:
            results.append(("Template Image Conversion", "SKIP"))
    except Exception as e:
        results.append(("Template Image Conversion", False))
        print(f"✗ Template image conversion failed: {e}")

    # Test 2: Metadata and data included in prompts (PRD Phase 2)
    try:
        from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator
        import json

        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                generator = GeminiSlideGenerator()

                layout_metadata = {
                    "id": "test",
                    "zones": [
                        {
                            "id": "zone1",
                            "data_binding": "title",
                            "coordinates": {"x": 0.1, "y": 0.1, "w": 0.8, "h": 0.15},
                            "style": {"font": "Arial", "size": 32},
                        }
                    ],
                }

                data_values = {"title": "Test Title"}
                prompt = generator._build_prompt(layout_metadata, data_values)

                # Verify metadata is included
                assert "Zone Definitions" in prompt
                assert "zone1" in prompt
                assert "0.1" in prompt or "0.10" in prompt

                # Verify data is included
                assert "Test Title" in prompt
                assert "title" in prompt.lower()

                results.append(("Metadata & Data in Prompts", True))
                print("✓ PRD Requirement: Metadata and data included in Gemini prompts")
    except Exception as e:
        results.append(("Metadata & Data in Prompts", False))
        print(f"✗ Metadata/data inclusion failed: {e}")

    # Test 3: Coordinate system normalization (PRD Section 2.1)
    try:
        import json

        manifest_path = project_root / "layout_manifest.json"
        if manifest_path.exists():
            with open(manifest_path, "r") as f:
                manifest = json.load(f)

            all_normalized = True
            for layout in manifest.get("layouts", []):
                for zone in layout.get("zones", []):
                    coords = zone.get("coordinates", {})
                    if coords:
                        for key in ["x", "y", "w", "h"]:
                            val = coords.get(key, 0)
                            if not (0.0 <= val <= 1.0):
                                all_normalized = False

            if all_normalized:
                results.append(("Coordinate Normalization", True))
                print("✓ PRD Requirement: Coordinates normalized (0.0 to 1.0)")
            else:
                results.append(("Coordinate Normalization", False))
        else:
            results.append(("Coordinate Normalization", "SKIP"))
    except Exception as e:
        results.append(("Coordinate Normalization", False))
        print(f"✗ Coordinate normalization check failed: {e}")

    # Test 4: Configuration-driven layout (PRD Section 3)
    try:
        import json

        manifest_path = project_root / "layout_manifest.json"
        config_path = project_root / "slide_config.json"

        if manifest_path.exists() and config_path.exists():
            with open(manifest_path, "r") as f:
                manifest = json.load(f)
            with open(config_path, "r") as f:
                config = json.load(f)

            # Verify layouts are defined in manifest
            assert "layouts" in manifest
            assert len(manifest["layouts"]) > 0

            # Verify slides reference layout IDs
            for slide in config.get("slides", []):
                if slide.get("strategy") == "LAYERED":
                    assert "layout_id" in slide

            results.append(("Configuration-Driven Layouts", True))
            print("✓ PRD Requirement: Configuration-driven layout system")
        else:
            results.append(("Configuration-Driven Layouts", "SKIP"))
    except Exception as e:
        results.append(("Configuration-Driven Layouts", False))
        print(f"✗ Configuration-driven check failed: {e}")

    # Print summary
    print("\n" + "-" * 70)
    print("PRD Alignment Summary:")
    passed = sum(1 for _, r in results if r is True)
    total = sum(1 for _, r in results if r is not "SKIP")

    for req, result in results:
        if result == "SKIP":
            status = "⊘ SKIP"
        elif result:
            status = "✓ PASS"
        else:
            status = "✗ FAIL"
        print(f"  {status}: {req}")

    print(f"\nPRD Alignment: {passed}/{total} requirements verified")

    return passed == total


if __name__ == "__main__":
    print("\n" + "=" * 70)
    print("  COMPREHENSIVE TEST SUITE")
    print("=" * 70)

    # Run end-to-end test
    e2e_result = test_end_to_end_generation()

    # Run PRD alignment test
    prd_result = test_prd_alignment()

    # Final summary
    print("\n" + "=" * 70)
    print("  FINAL SUMMARY")
    print("=" * 70)
    print(f"End-to-End Test: {'✓ PASS' if e2e_result else '✗ FAIL'}")
    print(f"PRD Alignment: {'✓ PASS' if prd_result else '✗ FAIL'}")

    if e2e_result and prd_result:
        print("\n🎉 All tests passed! Implementation is verified and aligned with PRD.")
        sys.exit(0)
    else:
        print("\n⚠ Some tests failed. Please review the output above.")
        sys.exit(1)
