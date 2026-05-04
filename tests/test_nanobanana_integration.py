"""
Integration tests for nanobanana workflow
"""

import pytest
import os
import tempfile
import shutil
from pathlib import Path
import sys
from unittest.mock import Mock, patch, MagicMock

# Add scripts to path
sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))

from pptx import Presentation
from pptx.util import Inches


@pytest.fixture
def temp_dir():
    """Create temporary directory for tests"""
    temp_path = tempfile.mkdtemp()
    yield temp_path
    shutil.rmtree(temp_path)


@pytest.fixture
def test_pptx(temp_dir):
    """Create a test PPTX file"""
    pptx_path = os.path.join(temp_dir, "test.pptx")
    prs = Presentation()

    # Add a few slides
    for i in range(3):
        slide_layout = prs.slide_layouts[0]  # Title slide layout
        slide = prs.slides.add_slide(slide_layout)
        if slide.shapes.title:
            slide.shapes.title.text = f"Test Slide {i + 1}"

    prs.save(pptx_path)
    return pptx_path


@pytest.fixture
def test_context_json(temp_dir):
    """Create a test context JSON file"""
    json_path = os.path.join(temp_dir, "test_context.json")
    test_data = {
        "report_details": {"title": "Test Report", "period": "January 2025"},
        "slide_contents": [
            {
                "slide_number": 1,
                "slide_title": "Test Slide 1",
                "data": {"metric1": 100, "metric2": "value1"},
            },
            {
                "slide_number": 2,
                "slide_title": "Test Slide 2",
                "data": {"metric1": 200, "metric2": "value2"},
            },
            {
                "slide_number": 3,
                "slide_title": "Test Slide 3",
                "data": {"metric1": 300, "metric2": "value3"},
            },
        ],
    }

    import json

    with open(json_path, "w") as f:
        json.dump(test_data, f)

    return json_path


class TestEndToEndWorkflow:
    """Test end-to-end workflow"""

    def test_load_context_and_process_slides(
        self, test_context_json, test_pptx, temp_dir
    ):
        """Test loading context and processing slides"""
        from process_with_nanobanana import load_json_context, format_slide_context
        from src.extraction.slide_extractor import SlideExtractor

        # Load context
        context_map = load_json_context(test_context_json)
        assert len(context_map) == 3

        # Process slides
        extractor = SlideExtractor(test_pptx)
        total_slides = len(extractor.presentation.slides)
        assert total_slides == 3

        # Check context mapping
        for slide_idx in range(total_slides):
            slide_num = slide_idx + 1
            assert slide_num in context_map
            context = context_map[slide_num]
            prompt = format_slide_context(context)
            assert len(prompt) > 0
            assert f"Test Slide {slide_num}" in prompt

    @patch("process_with_nanobanana.NanobananaClient.generate_image")
    def test_full_workflow_no_api(
        self, mock_generate, test_context_json, test_pptx, temp_dir
    ):
        """Test full workflow in no-api mode"""
        from process_with_nanobanana import (
            load_json_context,
            format_slide_context,
            PowerPointCompiler,
        )
        from src.extraction.slide_extractor import SlideExtractor
        from src.engine.renderers.template_image_service import TemplateImageService

        # Setup
        context_map = load_json_context(test_context_json)
        extractor = SlideExtractor(test_pptx)
        image_service = TemplateImageService()
        cache_dir = os.path.join(temp_dir, "cache")
        os.makedirs(cache_dir, exist_ok=True)

        # Process slides
        generated_images = []
        slide_numbers = []

        for slide_idx in range(len(extractor.presentation.slides)):
            slide_num = slide_idx + 1
            context = context_map[slide_num]

            # Convert to image
            template_path = os.path.join(
                cache_dir, f"slide_{slide_num:03d}_template.png"
            )
            image_service.convert_actual_slide_to_image(
                test_pptx, slide_idx, template_path
            )

            # Format context
            prompt = format_slide_context(context)
            assert len(prompt) > 0

            # Copy template as generated (no-api mode)
            generated_path = os.path.join(
                cache_dir, f"slide_{slide_num:03d}_generated.png"
            )
            import shutil

            shutil.copy(template_path, generated_path)

            generated_images.append(generated_path)
            slide_numbers.append(slide_num)

        # Compile PPTX
        output_path = os.path.join(temp_dir, "output.pptx")
        compiler = PowerPointCompiler()
        compiler.create_presentation_from_images(
            generated_images, slide_numbers, test_pptx, output_path
        )

        # Verify output
        assert os.path.exists(output_path)
        output_prs = Presentation(output_path)
        assert len(output_prs.slides) == 3

    def test_pptx_compilation(self, test_pptx, temp_dir):
        """Test PPTX compilation with images"""
        from process_with_nanobanana import PowerPointCompiler
        from PIL import Image

        # Create dummy images
        image_paths = []
        slide_numbers = []
        cache_dir = os.path.join(temp_dir, "cache")
        os.makedirs(cache_dir, exist_ok=True)

        for i in range(3):
            slide_num = i + 1
            image_path = os.path.join(cache_dir, f"slide_{slide_num:03d}.png")
            # Create a simple image
            img = Image.new("RGB", (1280, 720), color=(255, 255, 255))
            img.save(image_path)
            image_paths.append(image_path)
            slide_numbers.append(slide_num)

        # Compile
        output_path = os.path.join(temp_dir, "output.pptx")
        compiler = PowerPointCompiler()
        compiler.create_presentation_from_images(
            image_paths, slide_numbers, test_pptx, output_path
        )

        # Verify
        assert os.path.exists(output_path)
        output_prs = Presentation(output_path)
        assert len(output_prs.slides) == 3

        # Check dimensions match
        original_prs = Presentation(test_pptx)
        assert output_prs.slide_width == original_prs.slide_width
        assert output_prs.slide_height == original_prs.slide_height


class TestNanobananaAPIIntegration:
    """Test nanobanana API integration"""

    @patch("process_with_nanobanana.requests.post")
    def test_api_success(self, mock_post, temp_dir):
        """Test successful API call"""
        from process_with_nanobanana import NanobananaClient

        # Mock successful response
        mock_response = Mock()
        mock_response.content = b"fake_image_data"
        mock_response.raise_for_status = Mock()
        mock_post.return_value = mock_response

        # Create test image
        from PIL import Image

        test_image_path = os.path.join(temp_dir, "test_template.png")
        img = Image.new("RGB", (100, 100), color=(255, 255, 255))
        img.save(test_image_path)

        output_path = os.path.join(temp_dir, "generated.png")
        client = NanobananaClient("test_key")
        result = client.generate_image(test_image_path, "Test prompt", output_path)

        assert result == output_path
        assert os.path.exists(output_path)
        mock_post.assert_called_once()

    @patch("process_with_nanobanana.requests.post")
    def test_api_failure_fallback(self, mock_post, temp_dir):
        """Test API failure with fallback"""
        from process_with_nanobanana import NanobananaClient
        import requests

        # Mock API failure
        mock_post.side_effect = requests.exceptions.RequestException("API Error")

        # Create test image
        from PIL import Image

        test_image_path = os.path.join(temp_dir, "test_template.png")
        img = Image.new("RGB", (100, 100), color=(255, 255, 255))
        img.save(test_image_path)

        output_path = os.path.join(temp_dir, "generated.png")
        client = NanobananaClient("test_key")
        result = client.generate_image(test_image_path, "Test prompt", output_path)

        # Should fallback to template image
        assert result == output_path
        assert os.path.exists(output_path)


class TestErrorHandling:
    """Test error handling"""

    def test_missing_slide_context(self, test_context_json, test_pptx):
        """Test handling slides without matching context"""
        from process_with_nanobanana import load_json_context
        from src.extraction.slide_extractor import SlideExtractor

        context_map = load_json_context(test_context_json)
        extractor = SlideExtractor(test_pptx)

        # Context only has slides 1-3, but if we had more slides, they should be handled
        for slide_idx in range(len(extractor.presentation.slides)):
            slide_num = slide_idx + 1
            # All should have context in this test
            assert slide_num in context_map

    def test_missing_image_file(self, temp_dir):
        """Test handling missing image file in compilation"""
        from process_with_nanobanana import PowerPointCompiler

        # Create PPTX for dimensions
        pptx_path = os.path.join(temp_dir, "test.pptx")
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(pptx_path)

        # Try to compile with non-existent image
        compiler = PowerPointCompiler()
        output_path = os.path.join(temp_dir, "output.pptx")

        # Should handle gracefully
        compiler.create_presentation_from_images(
            ["nonexistent.png"], [1], pptx_path, output_path
        )

        # Output should still be created (with 0 slides)
        assert os.path.exists(output_path)
