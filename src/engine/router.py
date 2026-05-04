from pptx import Presentation
from ..config import ProjectConfig
from .renderers.base import RenderStrategy
from .renderers.native import NativeStrategy
from .renderers.ai import AiStrategy
from .renderers.composition import LayeredCompositionStrategy
from .renderers.background_service import BackgroundService
from .renderers.template_image_service import TemplateImageService
from .renderers.gemini_slide_generator import GeminiSlideGenerator
from .renderers.gemini_strategy import GeminiSlideStrategy
from typing import Dict
import json
import os


class PresentationRouter:
    def __init__(self, config: ProjectConfig):
        self.config = config

        # Initialize Services for Gemini-based generation
        self.template_service = TemplateImageService()
        self.gemini_generator: GeminiSlideGenerator | None = None
        try:
            self.gemini_generator = GeminiSlideGenerator()
        except Exception as e:
            print(f"Warning: Could not initialize Gemini generator: {e}")

        # Initialize legacy services (for backward compatibility)
        self.background_service = BackgroundService()

        # Load Layout Manifest
        manifest_path = "layout_manifest.json"
        if os.path.exists(manifest_path):
            with open(manifest_path, "r") as f:
                self.layout_manifest = json.load(f)
        else:
            self.layout_manifest = {}
            print(f"Warning: Layout manifest not found at {manifest_path}")

        # Initialize strategies
        strategies: Dict[str, RenderStrategy] = {
            "NATIVE": NativeStrategy(),
            "AI_GEN": AiStrategy(),
        }

        # Use Gemini strategy if available, otherwise fall back to layered composition
        if self.gemini_generator:
            strategies["LAYERED"] = GeminiSlideStrategy(
                self.template_service, self.gemini_generator, self.layout_manifest
            )
        else:
            strategies["LAYERED"] = LayeredCompositionStrategy(
                self.background_service, self.layout_manifest
            )

        self.strategies = strategies

    def generate_presentation(self, data_context: dict, output_path: str):
        prs = Presentation(self.config.base_template_path)

        # Store template path in presentation object for strategies that need it
        prs._base_template_path = self.config.base_template_path

        for slide_config in self.config.slides:
            strategy = self.strategies.get(slide_config.strategy)

            # Auto-detect strategy if not specified but layout_id exists?
            # For now rely on config content.

            if strategy:
                strategy.render(slide_config, data_context, prs)
            else:
                print(f"Unknown strategy: {slide_config.strategy}")

        prs.save(output_path)
        print(f"Presentation saved to {output_path}")
