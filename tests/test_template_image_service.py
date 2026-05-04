"""
Tests for TemplateImageService.
"""

import pytest
import os
import tempfile
import shutil
from pathlib import Path
from unittest.mock import Mock, patch, MagicMock
from PIL import Image

from src.engine.renderers.template_image_service import TemplateImageService


class TestTemplateImageService:
    """Test suite for TemplateImageService."""

    def test_template_image_service_init(self, temp_dir):
        """Verify service initializes and creates cache directory."""
        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        assert service.cache_dir == cache_dir
        assert os.path.exists(cache_dir)

    def test_get_template_slide_image_cached(self, temp_dir, sample_template_path):
        """Verify cached images are returned without regeneration."""
        if not sample_template_path:
            pytest.skip("Sample template not found")

        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        # Create a cached image
        cached_path = os.path.join(cache_dir, "test_layout.png")
        test_image = Image.new("RGB", (1920, 1080), color=(255, 255, 255))
        test_image.save(cached_path)

        # Should return cached image
        result = service.get_template_slide_image(
            sample_template_path, layout_index=0, layout_id="test_layout"
        )

        assert result == cached_path
        assert os.path.exists(result)

    def test_get_template_slide_image_generation(self, temp_dir, sample_template_path):
        """Verify template slides are converted to images."""
        if not sample_template_path:
            pytest.skip("Sample template not found")

        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        # Generate image (should create new file)
        result = service.get_template_slide_image(
            sample_template_path, layout_index=0, layout_id="test_generation"
        )

        assert os.path.exists(result)
        assert result.endswith(".png")

        # Verify it's a valid image
        img = Image.open(result)
        assert img.size[0] > 0 and img.size[1] > 0

    def test_get_template_slide_image_invalid_layout(
        self, temp_dir, sample_template_path
    ):
        """Verify fallback when layout index is out of range."""
        if not sample_template_path:
            pytest.skip("Sample template not found")

        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        # Use invalid layout index (should fallback to 0)
        result = service.get_template_slide_image(
            sample_template_path, layout_index=999, layout_id="invalid_layout"
        )

        assert os.path.exists(result)

    def test_get_template_slide_image_missing_template(self, temp_dir):
        """Verify error handling for missing PPT file."""
        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        # Should create placeholder image
        result = service.get_template_slide_image(
            "nonexistent_template.pptx", layout_index=0, layout_id="missing_template"
        )

        assert os.path.exists(result)
        assert result.endswith(".png")

    def test_convert_slide_to_image_dimensions(self, temp_dir, sample_template_path):
        """Verify correct slide dimensions (EMU to pixels conversion)."""
        if not sample_template_path:
            pytest.skip("Sample template not found")

        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        output_path = os.path.join(cache_dir, "dimension_test.png")
        result = service._convert_slide_to_image(
            sample_template_path, layout_index=0, output_path=output_path
        )

        assert os.path.exists(result)
        img = Image.open(result)

        # Verify reasonable dimensions (should be around 960x720 for 10x7.5 inch slide)
        assert img.size[0] > 500  # At least reasonable width
        assert img.size[1] > 300  # At least reasonable height

    def test_placeholder_image_creation(self, temp_dir):
        """Verify placeholder images are created on failure."""
        cache_dir = os.path.join(temp_dir, "cache")
        service = TemplateImageService(cache_dir=cache_dir)

        output_path = os.path.join(cache_dir, "placeholder.png")
        result = service._create_placeholder_image(output_path, 1920, 1080)

        assert os.path.exists(result)
        assert result == output_path

        img = Image.open(result)
        assert img.size == (1920, 1080)
