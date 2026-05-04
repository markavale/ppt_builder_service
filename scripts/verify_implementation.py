#!/usr/bin/env python3
"""
Manual verification script to test implementation and PRD alignment.
Run this script to verify all features work correctly.
"""

import os
import sys
from pathlib import Path

# Add project root to path
project_root = Path(__file__).parent
sys.path.insert(0, str(project_root))


def print_section(title):
    """Print a formatted section header."""
    print("\n" + "=" * 70)
    print(f"  {title}")
    print("=" * 70)


def test_imports():
    """Test that all modules can be imported."""
    print_section("Testing Module Imports")

    try:
        from src.engine.renderers.template_image_service import TemplateImageService

        print("✓ TemplateImageService imported successfully")
    except Exception as e:
        print(f"✗ TemplateImageService import failed: {e}")
        return False

    try:
        from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

        print("✓ GeminiSlideGenerator imported successfully")
    except Exception as e:
        print(f"✗ GeminiSlideGenerator import failed: {e}")
        return False

    try:
        from src.engine.renderers.gemini_strategy import GeminiSlideStrategy

        print("✓ GeminiSlideStrategy imported successfully")
    except Exception as e:
        print(f"✗ GeminiSlideStrategy import failed: {e}")
        return False

    try:
        from src.engine.router import PresentationRouter

        print("✓ PresentationRouter imported successfully")
    except Exception as e:
        print(f"✗ PresentationRouter import failed: {e}")
        return False

    try:
        from src.data.ingestion import DataIngestion

        print("✓ DataIngestion imported successfully")
    except Exception as e:
        print(f"✗ DataIngestion import failed: {e}")
        return False

    return True


def test_file_structure():
    """Test that required files exist."""
    print_section("Testing File Structure")

    required_files = [
        "layout_manifest.json",
        "slide_config.json",
        "data/templates/master.pptx",
        "data/raw_data.xlsx",
    ]

    all_exist = True
    for file_path in required_files:
        full_path = project_root / file_path
        if full_path.exists():
            print(f"✓ {file_path} exists")
        else:
            print(f"✗ {file_path} missing")
            all_exist = False

    return all_exist


def test_template_image_service():
    """Test TemplateImageService functionality."""
    print_section("Testing TemplateImageService")

    try:
        from src.engine.renderers.template_image_service import TemplateImageService

        template_path = project_root / "data" / "templates" / "master.pptx"
        if not template_path.exists():
            print("⚠ Template file not found, skipping test")
            return True

        cache_dir = project_root / "data" / "cache" / "template_slides"
        service = TemplateImageService(cache_dir=str(cache_dir))
        print("✓ TemplateImageService initialized")

        # Test getting template image
        result = service.get_template_slide_image(
            str(template_path), layout_index=0, layout_id="test_layout"
        )

        if os.path.exists(result):
            print(f"✓ Template image generated: {result}")
            return True
        else:
            print(f"✗ Template image not found: {result}")
            return False

    except Exception as e:
        print(f"✗ TemplateImageService test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def test_data_ingestion():
    """Test data ingestion functionality."""
    print_section("Testing Data Ingestion")

    try:
        from src.data.ingestion import DataIngestion

        excel_path = project_root / "data" / "raw_data.xlsx"
        if not excel_path.exists():
            print("⚠ Excel file not found, skipping test")
            return True

        ingestion = DataIngestion(str(excel_path))
        schema = ingestion.load_data()
        print("✓ Data loaded successfully")

        # Verify Star Schema structure
        assert hasattr(schema, "fact_coverage")
        assert hasattr(schema, "dim_media")
        assert hasattr(schema, "dim_date")
        assert hasattr(schema, "dim_topic")
        print("✓ Star Schema structure verified")

        # Test context generation
        context = schema.get_context()
        required_keys = [
            "monthly_stats",
            "summary_stats",
            "competitor_stats",
            "executive_main",
            "executive_split",
        ]
        for key in required_keys:
            assert key in context, f"Missing key: {key}"
        print("✓ Context generation verified")

        return True

    except Exception as e:
        print(f"✗ Data ingestion test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def test_layout_manifest():
    """Test layout manifest structure."""
    print_section("Testing Layout Manifest")

    try:
        import json

        manifest_path = project_root / "layout_manifest.json"
        if not manifest_path.exists():
            print("✗ layout_manifest.json not found")
            return False

        with open(manifest_path, "r") as f:
            manifest = json.load(f)

        assert "layouts" in manifest
        print("✓ Layout manifest structure verified")

        # Verify coordinate normalization (PRD requirement)
        for layout in manifest.get("layouts", []):
            for zone in layout.get("zones", []):
                coords = zone.get("coordinates", {})
                if coords:
                    x, y, w, h = (
                        coords.get("x", 0),
                        coords.get("y", 0),
                        coords.get("w", 0),
                        coords.get("h", 0),
                    )
                    assert 0.0 <= x <= 1.0, f"x coordinate out of range: {x}"
                    assert 0.0 <= y <= 1.0, f"y coordinate out of range: {y}"
                    assert 0.0 <= w <= 1.0, f"w coordinate out of range: {w}"
                    assert 0.0 <= h <= 1.0, f"h coordinate out of range: {h}"

        print("✓ Coordinate normalization verified (PRD requirement)")
        return True

    except Exception as e:
        print(f"✗ Layout manifest test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def test_gemini_generator_prompt():
    """Test Gemini prompt construction."""
    print_section("Testing Gemini Prompt Construction")

    try:
        from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator
        import os
        from unittest.mock import patch

        # Mock environment
        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                generator = GeminiSlideGenerator(
                    cache_dir=str(project_root / "data" / "cache" / "generated_slides")
                )

                # Test prompt building
                layout_metadata = {
                    "id": "test_layout",
                    "zones": [
                        {
                            "id": "title_zone",
                            "data_binding": "title",
                            "coordinates": {"x": 0.1, "y": 0.1, "w": 0.8, "h": 0.15},
                            "style": {"font": "Arial", "size": 32, "bold": True},
                        }
                    ],
                    "generation_instructions": "Test instructions",
                }

                data_values = {"title": "Test Title", "body_text": "Test body"}

                prompt = generator._build_prompt(layout_metadata, data_values)

                # Verify prompt contains required elements
                assert "Zone Definitions" in prompt
                assert "Data to Fill" in prompt
                assert "Test Title" in prompt
                assert "title_zone" in prompt
                print("✓ Prompt structure verified")
                print("✓ Metadata inclusion verified (PRD requirement)")
                print("✓ Data inclusion verified (PRD requirement)")

                return True

    except Exception as e:
        print(f"✗ Gemini prompt test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def test_router_initialization():
    """Test router initialization."""
    print_section("Testing Router Initialization")

    try:
        from src.config import ConfigLoader
        from src.engine.router import PresentationRouter
        import os
        from unittest.mock import patch

        config_path = project_root / "slide_config.json"
        if not config_path.exists():
            print("⚠ slide_config.json not found, skipping test")
            return True

        config = ConfigLoader.load(str(config_path))
        print("✓ Config loaded successfully")

        # Test router initialization with mocked Gemini
        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                router = PresentationRouter(config)
                print("✓ Router initialized successfully")

                # Verify strategies are registered
                assert "LAYERED" in router.strategies
                assert "NATIVE" in router.strategies
                print("✓ Strategies registered correctly")

                return True

    except Exception as e:
        print(f"✗ Router initialization test failed: {e}")
        import traceback

        traceback.print_exc()
        return False


def main():
    """Run all verification tests."""
    print("\n" + "=" * 70)
    print("  IMPLEMENTATION VERIFICATION & PRD ALIGNMENT TEST")
    print("=" * 70)

    results = []

    # Run tests
    results.append(("Module Imports", test_imports()))
    results.append(("File Structure", test_file_structure()))
    results.append(("TemplateImageService", test_template_image_service()))
    results.append(("Data Ingestion", test_data_ingestion()))
    results.append(("Layout Manifest", test_layout_manifest()))
    results.append(("Gemini Prompt Construction", test_gemini_generator_prompt()))
    results.append(("Router Initialization", test_router_initialization()))

    # Print summary
    print_section("Test Summary")

    passed = sum(1 for _, result in results if result)
    total = len(results)

    for test_name, result in results:
        status = "✓ PASS" if result else "✗ FAIL"
        print(f"{status}: {test_name}")

    print(f"\nTotal: {passed}/{total} tests passed")

    if passed == total:
        print("\n🎉 All tests passed! Implementation is verified.")
        return 0
    else:
        print(f"\n⚠ {total - passed} test(s) failed. Please review the errors above.")
        return 1


if __name__ == "__main__":
    sys.exit(main())
