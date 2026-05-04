"""
Integration tests for end-to-end presentation generation.
"""

import pytest
import os
import tempfile
from pathlib import Path
from unittest.mock import patch, Mock

from src.config import ConfigLoader
from src.data.ingestion import DataIngestion
from src.engine.router import PresentationRouter


class TestIntegrationPresentation:
    """Integration tests for presentation generation."""

    def test_full_presentation_generation(self, project_root, temp_dir):
        """Generate complete presentation from Excel → PPTX."""
        # Check if required files exist
        excel_path = project_root / "data" / "raw_data.xlsx"
        config_path = project_root / "slide_config.json"

        if not excel_path.exists() or not config_path.exists():
            pytest.skip("Required files not found")

        # Load config and data
        config = ConfigLoader.load(str(config_path))
        ingestion = DataIngestion(str(excel_path))
        schema = ingestion.load_data()
        data_context = schema.get_context()

        # Generate presentation
        output_path = os.path.join(temp_dir, "test_presentation.pptx")

        # Mock Gemini API to avoid actual API calls
        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                router = PresentationRouter(config)
                router.generate_presentation(data_context, output_path)

        # Verify output file exists
        assert os.path.exists(output_path)
        assert output_path.endswith(".pptx")

    def test_router_initialization(self, project_root):
        """Verify router initializes all services."""
        config_path = project_root / "slide_config.json"
        if not config_path.exists():
            pytest.skip("Config file not found")

        config = ConfigLoader.load(str(config_path))

        with patch.dict(os.environ, {"GEMINI_API_KEY": "test_key"}):
            with patch("src.engine.renderers.gemini_slide_generator.genai"):
                router = PresentationRouter(config)

                assert router.template_service is not None
                assert router.config == config
                assert "LAYERED" in router.strategies
                assert "NATIVE" in router.strategies

    def test_router_gemini_fallback(self, project_root):
        """Verify fallback to LayeredCompositionStrategy when Gemini unavailable."""
        config_path = project_root / "slide_config.json"
        if not config_path.exists():
            pytest.skip("Config file not found")

        config = ConfigLoader.load(str(config_path))

        # Remove API key to trigger fallback
        with patch.dict(os.environ, {}, clear=True):
            router = PresentationRouter(config)

            # Should use LayeredCompositionStrategy
            assert "LAYERED" in router.strategies
            # Strategy should be LayeredCompositionStrategy, not GeminiSlideStrategy
            from src.engine.renderers.composition import LayeredCompositionStrategy

            assert isinstance(router.strategies["LAYERED"], LayeredCompositionStrategy)
