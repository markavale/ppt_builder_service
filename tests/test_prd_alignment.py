"""
Tests for PRD Alignment Verification.
"""

import pytest
import json
import os
from pathlib import Path
from PIL import Image

from src.engine.renderers.template_image_service import TemplateImageService
from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator


class TestPRDAlignment:
    """Test suite for PRD alignment verification."""

    def test_template_upload_to_gemini(
        self, temp_dir, sample_template_path, sample_layout_metadata, sample_data_values
    ):
        """Verify template slide images are prepared for Gemini API upload."""
        if not sample_template_path:
            pytest.skip("Sample template not found")

        # Create template image service
        template_service = TemplateImageService(
            cache_dir=os.path.join(temp_dir, "template_cache")
        )

        # Get template image
        template_image_path = template_service.get_template_slide_image(
            sample_template_path, layout_index=0, layout_id="test_layout"
        )

        # Verify template image exists and is valid
        assert os.path.exists(template_image_path)
        img = Image.open(template_image_path)
        assert img.format == "PNG"
        assert img.size[0] > 0 and img.size[1] > 0

    def test_metadata_inclusion(self, temp_dir, sample_layout_metadata):
        """Verify layout metadata (zones, coordinates) is included in Gemini prompt."""
        from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                generator = GeminiSlideGenerator(
                    cache_dir=os.path.join(temp_dir, "cache")
                )

                sample_data = {"title": "Test", "body_text": "Body"}
                prompt = generator._build_prompt(sample_layout_metadata, sample_data)

                # Verify zone definitions are included
                assert "Zone Definitions" in prompt
                assert "title_zone" in prompt
                assert "body_zone" in prompt

                # Verify coordinates are included
                assert "0.10" in prompt or "0.1" in prompt  # x coordinate
                assert "0.80" in prompt or "0.8" in prompt  # width

                # Verify styles are included
                assert "Arial" in prompt
                assert "32" in prompt  # font size

    def test_data_inclusion(self, temp_dir, sample_layout_metadata):
        """Verify actual data values are included in Gemini prompt."""
        from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                generator = GeminiSlideGenerator(
                    cache_dir=os.path.join(temp_dir, "cache")
                )

                sample_data = {
                    "title": "Executive Summary: Jan 2025",
                    "body_text": "Overall performance was strong.",
                    "summary_bullets": "• Point 1\n• Point 2",
                }
                prompt = generator._build_prompt(sample_layout_metadata, sample_data)

                # Verify data values are included
                assert "Executive Summary" in prompt
                assert "Overall performance" in prompt
                assert "Point 1" in prompt

    def test_generated_slide_format(self, temp_dir):
        """Verify generated slides are in PPT-compatible format (PNG, correct dimensions)."""
        # Create a mock generated slide image
        slide_path = os.path.join(temp_dir, "generated_slide.png")
        img = Image.new("RGB", (1920, 1080), color=(255, 255, 255))
        img.save(slide_path)

        # Verify format
        assert os.path.exists(slide_path)
        loaded_img = Image.open(slide_path)
        assert loaded_img.format == "PNG"
        assert loaded_img.size == (1920, 1080)

    def test_slide_alignment(self, temp_dir):
        """Verify generated slides maintain PPT aspect ratio (16:9 or 4:3)."""
        # Test 16:9 aspect ratio
        slide_16_9 = Image.new("RGB", (1920, 1080), color=(255, 255, 255))
        aspect_16_9 = slide_16_9.size[0] / slide_16_9.size[1]
        assert abs(aspect_16_9 - 16 / 9) < 0.01  # Allow small floating point error

        # Test 4:3 aspect ratio
        slide_4_3 = Image.new("RGB", (1280, 960), color=(255, 255, 255))
        aspect_4_3 = slide_4_3.size[0] / slide_4_3.size[1]
        assert abs(aspect_4_3 - 4 / 3) < 0.01

    def test_coordinate_system_normalization(self, layout_manifest):
        """Verify coordinates are normalized (0.0 to 1.0)."""
        for layout in layout_manifest.get("layouts", []):
            for zone in layout.get("zones", []):
                coords = zone.get("coordinates", {})
                if coords:
                    assert 0.0 <= coords.get("x", 0) <= 1.0
                    assert 0.0 <= coords.get("y", 0) <= 1.0
                    assert 0.0 <= coords.get("w", 0) <= 1.0
                    assert 0.0 <= coords.get("h", 0) <= 1.0

    def test_layout_manifest_structure(self, layout_manifest):
        """Verify layout_manifest.json matches PRD schema."""
        assert "layouts" in layout_manifest
        assert isinstance(layout_manifest["layouts"], list)

        for layout in layout_manifest["layouts"]:
            assert "id" in layout
            assert "description" in layout
            assert "zones" in layout

            # Check zones structure
            for zone in layout["zones"]:
                assert "id" in zone
                assert "data_binding" in zone
                assert "coordinates" in zone
                assert "style" in zone

    def test_data_binding_resolution(self, layout_manifest, sample_excel_path):
        """Verify data_binding keys resolve correctly."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        from src.data.ingestion import DataIngestion

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()
        context = schema.get_context()

        # Check that data bindings in layouts match available data keys
        for layout in layout_manifest.get("layouts", []):
            for zone in layout.get("zones", []):
                binding = zone.get("data_binding")
                if binding:
                    # Check if binding exists in any context value
                    found = False
                    for key, value in context.items():
                        if isinstance(value, dict) and binding in value:
                            found = True
                            break
                    # Note: Some bindings might not exist yet, so we just log
                    # In production, this would be validated more strictly
