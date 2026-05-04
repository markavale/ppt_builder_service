"""
Pytest configuration and fixtures for testing.
"""

import pytest
import os
import tempfile
import shutil
from pathlib import Path
from unittest.mock import Mock, MagicMock, patch
from PIL import Image
import json

# Get the project root directory
PROJECT_ROOT = Path(__file__).parent.parent


@pytest.fixture
def project_root():
    """Return the project root directory."""
    return PROJECT_ROOT


@pytest.fixture
def temp_dir():
    """Create a temporary directory for tests."""
    temp_path = tempfile.mkdtemp()
    yield temp_path
    shutil.rmtree(temp_path)


@pytest.fixture
def sample_template_path(project_root):
    """Return path to sample PPT template."""
    template_path = project_root / "data" / "templates" / "master.pptx"
    if template_path.exists():
        return str(template_path)
    return None


@pytest.fixture
def sample_excel_path(project_root):
    """Return path to sample Excel file."""
    excel_path = project_root / "data" / "raw_data.xlsx"
    if excel_path.exists():
        return str(excel_path)
    return None


@pytest.fixture
def layout_manifest(project_root):
    """Load layout manifest."""
    manifest_path = project_root / "layout_manifest.json"
    if manifest_path.exists():
        with open(manifest_path, "r") as f:
            return json.load(f)
    return {"layouts": []}


@pytest.fixture
def sample_layout_metadata():
    """Sample layout metadata for testing."""
    return {
        "id": "test_layout",
        "description": "Test layout",
        "template_slide_index": 0,
        "generation_instructions": "Test instructions",
        "zones": [
            {
                "id": "title_zone",
                "type": "TEXT_BOX",
                "data_binding": "title",
                "coordinates": {"x": 0.1, "y": 0.1, "w": 0.8, "h": 0.15},
                "style": {"font": "Arial", "size": 32, "bold": True, "color": "000000"},
            },
            {
                "id": "body_zone",
                "type": "TEXT_BODY",
                "data_binding": "body_text",
                "coordinates": {"x": 0.1, "y": 0.3, "w": 0.8, "h": 0.6},
                "style": {"font": "Calibri", "size": 14, "color": "333333"},
            },
        ],
    }


@pytest.fixture
def sample_data_values():
    """Sample data values for testing."""
    return {
        "title": "Test Title",
        "body_text": "This is test body text.",
        "summary_bullets": "• Point 1\n• Point 2",
    }


@pytest.fixture
def mock_gemini_response():
    """Mock Gemini API response."""
    mock_response = Mock()
    mock_image = Image.new("RGB", (1920, 1080), color=(255, 255, 255))

    # Mock candidate structure
    mock_candidate = Mock()
    mock_part = Mock()
    mock_part.inline_data = Mock()
    mock_part.inline_data.data = b"fake_image_data"
    mock_part.mime_type = "image/png"

    mock_content = Mock()
    mock_content.parts = [mock_part]
    mock_candidate.content = mock_content

    mock_response.candidates = [mock_candidate]
    mock_response.images = [mock_image]

    return mock_response


@pytest.fixture
def mock_presentation():
    """Mock PowerPoint presentation object."""
    mock_prs = Mock()
    mock_prs.slide_width = 9144000  # 10 inches in EMU
    mock_prs.slide_height = 6858000  # 7.5 inches in EMU
    mock_prs.slide_layouts = [Mock() for _ in range(10)]
    mock_prs.slides = Mock()
    mock_prs.slides.add_slide = Mock(return_value=Mock())
    return mock_prs
