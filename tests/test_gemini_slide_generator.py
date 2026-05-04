"""
Tests for GeminiSlideGenerator.
"""

import pytest
import os
import tempfile
from unittest.mock import Mock, patch, MagicMock
from PIL import Image

from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator


class TestGeminiSlideGenerator:
    """Test suite for GeminiSlideGenerator."""

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_gemini_generator_init(self, mock_genai, temp_dir):
        """Verify initialization with API key."""
        mock_genai.configure = Mock()
        mock_genai.GenerativeModel = Mock(return_value=Mock())

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))

        assert generator.api_key == "test_api_key"
        assert generator.cache_dir == os.path.join(temp_dir, "cache")
        assert os.path.exists(generator.cache_dir)

    @patch.dict(os.environ, {}, clear=True)
    def test_gemini_generator_missing_api_key(self, temp_dir):
        """Verify error when GEMINI_API_KEY is missing."""
        with pytest.raises(ValueError, match="GEMINI_API_KEY"):
            GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_build_prompt_structure(
        self, mock_genai, temp_dir, sample_layout_metadata, sample_data_values
    ):
        """Verify prompt includes zones, data, and instructions."""
        mock_genai.configure = Mock()
        mock_genai.GenerativeModel = Mock(return_value=Mock())

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))
        prompt = generator._build_prompt(sample_layout_metadata, sample_data_values)

        # Check prompt contains key sections
        assert "Zone Definitions" in prompt
        assert "Data to Fill" in prompt
        assert "Instructions" in prompt or "Additional Instructions" in prompt

        # Check data values are included
        assert "Test Title" in prompt
        assert "This is test body text" in prompt

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_build_prompt_zone_definitions(
        self, mock_genai, temp_dir, sample_layout_metadata, sample_data_values
    ):
        """Verify zone metadata is correctly formatted."""
        mock_genai.configure = Mock()
        mock_genai.GenerativeModel = Mock(return_value=Mock())

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))
        prompt = generator._build_prompt(sample_layout_metadata, sample_data_values)

        # Check zone information is included
        assert "title_zone" in prompt
        assert "body_zone" in prompt
        assert "0.10" in prompt or "0.1" in prompt  # x coordinate
        assert "Arial" in prompt  # Font name
        assert "32" in prompt  # Font size

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_build_prompt_data_values(
        self, mock_genai, temp_dir, sample_layout_metadata, sample_data_values
    ):
        """Verify data values are included in prompt."""
        mock_genai.configure = Mock()
        mock_genai.GenerativeModel = Mock(return_value=Mock())

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))
        prompt = generator._build_prompt(sample_layout_metadata, sample_data_values)

        # Check all data values are present
        assert "title" in prompt.lower()
        assert "body_text" in prompt.lower() or "body" in prompt.lower()
        assert "Test Title" in prompt
        assert "This is test body text" in prompt

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_generate_slide_caching(
        self, mock_genai, temp_dir, sample_layout_metadata, sample_data_values
    ):
        """Verify generated slides are cached."""
        mock_genai.configure = Mock()
        mock_model = Mock()
        mock_genai.GenerativeModel = Mock(return_value=mock_model)

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))

        # Create a template image
        template_path = os.path.join(temp_dir, "template.png")
        template_image = Image.new("RGB", (1920, 1080), color=(255, 255, 255))
        template_image.save(template_path)

        # Create cached image
        cache_path = os.path.join(temp_dir, "cache", "test_slide.png")
        os.makedirs(os.path.dirname(cache_path), exist_ok=True)
        cached_image = Image.new("RGB", (1920, 1080), color=(200, 200, 200))
        cached_image.save(cache_path)

        # Should return cached image without calling API
        result = generator.generate_slide(
            template_path,
            sample_layout_metadata,
            sample_data_values,
            "test_slide",
            force_new=False,
        )

        assert result == cache_path
        assert not mock_model.generate_content.called

    @patch.dict(os.environ, {"GEMINI_API_KEY": "test_api_key"})
    @patch("src.engine.renderers.gemini_slide_generator.genai")
    def test_generate_slide_missing_template(
        self, mock_genai, temp_dir, sample_layout_metadata, sample_data_values
    ):
        """Verify error handling for missing template image."""
        mock_genai.configure = Mock()
        mock_genai.GenerativeModel = Mock(return_value=Mock())

        generator = GeminiSlideGenerator(cache_dir=os.path.join(temp_dir, "cache"))

        with pytest.raises(FileNotFoundError):
            generator.generate_slide(
                "nonexistent_template.png",
                sample_layout_metadata,
                sample_data_values,
                "test_slide",
            )
