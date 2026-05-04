"""
Unit tests for process_with_nanobanana.py
"""

import pytest
import json
import os
import tempfile
from pathlib import Path
import sys

# Add scripts to path
sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))

from process_with_nanobanana import (
    load_json_context,
    format_slide_context,
    NanobananaClient,
    PowerPointCompiler,
)


class TestLoadJsonContext:
    """Test JSON context loading"""

    def test_load_valid_json(self):
        """Test loading valid JSON file"""
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            test_data = {
                "report_details": {"title": "Test Report"},
                "slide_contents": [
                    {
                        "slide_number": 1,
                        "slide_title": "Slide 1",
                        "data": {"key": "value"},
                    },
                    {
                        "slide_number": 2,
                        "slide_title": "Slide 2",
                        "data": {"key": "value2"},
                    },
                ],
            }
            json.dump(test_data, f)
            temp_path = f.name

        try:
            context_map = load_json_context(temp_path)
            assert len(context_map) == 2
            assert 1 in context_map
            assert 2 in context_map
            assert context_map[1]["slide_title"] == "Slide 1"
        finally:
            os.unlink(temp_path)

    def test_load_missing_file(self):
        """Test handling missing JSON file"""
        with pytest.raises(FileNotFoundError):
            load_json_context("nonexistent_file.json")

    def test_load_invalid_json(self):
        """Test handling invalid JSON format"""
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            f.write("invalid json content {")
            temp_path = f.name

        try:
            with pytest.raises(json.JSONDecodeError):
                load_json_context(temp_path)
        finally:
            os.unlink(temp_path)

    def test_load_missing_slide_contents(self):
        """Test handling JSON without slide_contents"""
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            json.dump({"report_details": {}}, f)
            temp_path = f.name

        try:
            with pytest.raises(ValueError, match="slide_contents"):
                load_json_context(temp_path)
        finally:
            os.unlink(temp_path)

    def test_load_missing_slide_number(self):
        """Test handling slides without slide_number"""
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            test_data = {
                "slide_contents": [
                    {"slide_title": "Slide 1", "data": {}},
                    {"slide_number": 2, "slide_title": "Slide 2", "data": {}},
                ]
            }
            json.dump(test_data, f)
            temp_path = f.name

        try:
            context_map = load_json_context(temp_path)
            # Should only include slide with slide_number
            assert len(context_map) == 1
            assert 2 in context_map
        finally:
            os.unlink(temp_path)


class TestFormatSlideContext:
    """Test context formatting"""

    def test_format_simple_data(self):
        """Test formatting slide with simple data structure"""
        slide_data = {
            "slide_number": 1,
            "slide_title": "Test Slide",
            "data": {"metric1": 100, "metric2": "value"},
        }
        prompt = format_slide_context(slide_data)

        assert "Test Slide" in prompt
        assert "Metric1" in prompt or "metric1" in prompt
        assert "100" in prompt
        assert len(prompt) > 0

    def test_format_nested_data(self):
        """Test formatting slide with nested data structures"""
        slide_data = {
            "slide_number": 2,
            "slide_title": "Nested Slide",
            "data": {"section": {"subsection": "value"}, "list": ["item1", "item2"]},
        }
        prompt = format_slide_context(slide_data)

        assert "Nested Slide" in prompt
        assert len(prompt) > 0

    def test_format_missing_fields(self):
        """Test formatting slide with missing fields"""
        slide_data = {"slide_number": 3}
        prompt = format_slide_context(slide_data)

        assert "Untitled Slide" in prompt or len(prompt) > 0

    def test_format_empty_data(self):
        """Test formatting slide with empty data"""
        slide_data = {"slide_number": 4, "slide_title": "Empty Slide", "data": {}}
        prompt = format_slide_context(slide_data)

        assert "Empty Slide" in prompt
        assert len(prompt) > 0

    def test_format_list_data(self):
        """Test formatting slide with list data"""
        slide_data = {
            "slide_number": 5,
            "slide_title": "List Slide",
            "data": {
                "items": [
                    {"name": "Item 1", "value": 10},
                    {"name": "Item 2", "value": 20},
                ]
            },
        }
        prompt = format_slide_context(slide_data)

        assert "List Slide" in prompt
        assert len(prompt) > 0

    def test_format_produces_readable_prompt(self):
        """Test that formatted prompt is readable"""
        slide_data = {
            "slide_number": 6,
            "slide_title": "Readable Slide",
            "data": {"key1": "value1", "key2": 42},
        }
        prompt = format_slide_context(slide_data)

        # Should be non-empty string
        assert isinstance(prompt, str)
        assert len(prompt) > 0
        # Should contain slide title
        assert "Readable Slide" in prompt


class TestNanobananaClient:
    """Test NanobananaClient"""

    def test_init(self):
        """Test client initialization"""
        client = NanobananaClient("test_api_key")
        assert client.api_key == "test_api_key"
        assert "nanobanana.io" in client.api_url

    def test_init_custom_url(self):
        """Test client initialization with custom URL"""
        custom_url = "https://custom.api.com/v1/generate"
        client = NanobananaClient("test_api_key", custom_url)
        assert client.api_url == custom_url


class TestPowerPointCompiler:
    """Test PowerPointCompiler"""

    def test_init(self):
        """Test compiler initialization"""
        compiler = PowerPointCompiler()
        assert compiler is not None
