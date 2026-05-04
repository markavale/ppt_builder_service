from pptx import Presentation  # type: ignore
from pptx.util import Inches
from ...config import SlideConfig
from .base import RenderStrategy
from .template_image_service import TemplateImageService
from .gemini_slide_generator import GeminiSlideGenerator
import os
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx import Presentation as PresentationType


class GeminiSlideStrategy(RenderStrategy):
    """
    Render strategy that uses Gemini API to generate complete slides from templates.
    """

    def __init__(
        self,
        template_image_service: TemplateImageService,
        gemini_generator: GeminiSlideGenerator,
        layout_manifest: dict,
    ):
        self.template_service = template_image_service
        self.gemini_generator = gemini_generator
        self.layouts = {l["id"]: l for l in layout_manifest.get("layouts", [])}

    def render(
        self, slide_config: SlideConfig, data_context: dict, prs: "PresentationType"
    ):
        """
        Renders a slide using Gemini API.

        Flow:
        1. Resolve layout definition from layout_manifest.json
        2. Get template slide image (from PPT template)
        3. Resolve data values from data_context
        4. Generate slide image using Gemini
        5. Insert generated image into PowerPoint
        """
        print(f"Rendering Gemini Slide: {slide_config.title}")

        # 1. Resolve Layout
        layout_id = slide_config.layout_id
        if not layout_id:
            # Fallback: try to use layout_index as string or use first layout
            if slide_config.layout_index is not None:
                layout_keys = list(self.layouts.keys())
                if 0 <= slide_config.layout_index < len(layout_keys):
                    layout_id = layout_keys[slide_config.layout_index]
                else:
                    layout_id = layout_keys[0] if layout_keys else None
            else:
                layout_id = list(self.layouts.keys())[0] if self.layouts else None

        if not layout_id or layout_id not in self.layouts:
            print(f"Error: Layout '{layout_id}' not found in manifest")
            return

        layout_def = self.layouts[layout_id]

        # 2. Get Template Slide Image
        # Get the base template path from the presentation object (set by router)
        base_template_path = getattr(
            prs, "_base_template_path", "data/templates/master.pptx"
        )

        # Get template slide index (if specified in layout metadata, otherwise use 0)
        template_slide_index = layout_def.get("template_slide_index", 0)

        try:
            template_image_path = self.template_service.get_template_slide_image(
                base_template_path, template_slide_index, layout_id
            )
        except Exception as e:
            print(f"Error getting template slide image: {e}")
            # Fallback: use a placeholder
            template_image_path = None

        if not template_image_path or not os.path.exists(template_image_path):
            print(f"Warning: Template image not found, skipping slide generation")
            return

        # 3. Resolve Data Values
        data = data_context.get(slide_config.data_key, {})

        # Map zone data bindings to actual values
        zone_data = {}
        for zone in layout_def.get("zones", []):
            binding = zone.get("data_binding")
            if binding and binding in data:
                zone_data[binding] = data[binding]

        # Also include all data values for context
        full_data = {**data, **zone_data}

        # 4. Generate Slide Image using Gemini
        slide_id = f"{slide_config.id}_{layout_id}"
        try:
            generated_image_path = self.gemini_generator.generate_slide(
                template_image_path, layout_def, full_data, slide_id, force_new=False
            )
        except Exception as e:
            print(f"Error generating slide with Gemini: {e}")
            # Fallback: use template image
            generated_image_path = template_image_path

        # 5. Create Slide and Insert Generated Image
        blank_layout = prs.slide_layouts[6]  # Blank layout
        slide = prs.slides.add_slide(blank_layout)

        slide_width = prs.slide_width
        slide_height = prs.slide_height

        if os.path.exists(generated_image_path):
            slide.shapes.add_picture(
                generated_image_path, 0, 0, slide_width, slide_height
            )
            print(f"  Slide image inserted successfully")
        else:
            print(f"  Warning: Generated image not found at {generated_image_path}")
