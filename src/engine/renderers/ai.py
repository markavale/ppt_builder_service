from pptx import Presentation
from pptx.util import Inches
from ...config import SlideConfig
from .base import RenderStrategy
import os
import shutil

class AiStrategy(RenderStrategy):
    def render(self, slide_config: SlideConfig, data_context: dict, prs: Presentation):
        print(f"Rendering AI Slide: {slide_config.title}")
        
        # Get Data
        data = data_context.get(slide_config.data_key, {})
        
        # Construct Prompt (Mock)
        prompt = slide_config.prompt_template.format(**data)
        print(f"  Generating Image with Prompt: {prompt}")
        
        # Mock API Call: Copy base image to a temporary location or just use it
        # In a real app, we would call the API and download the image
        generated_image_path = "generated_slide.png"
        
        # For mock, we copy the base_image_path if it exists, or create a dummy
        if slide_config.base_image_path and os.path.exists(slide_config.base_image_path):
             shutil.copy(slide_config.base_image_path, generated_image_path)
        else:
            # Create a dummy if missing (should be handled by setup)
            print("  Base image not found, using placeholder.")
            # In real scenario, we'd fail or generate noise.
            
        # Add Blank Slide
        blank_layout = prs.slide_layouts[6] # 6 is usually blank
        slide = prs.slides.add_slide(blank_layout)
        
        # Add Image (Full Screen)
        # Assuming 16:9 aspect ratio, 10x5.625 inches or similar
        # python-pptx default is 10x7.5 (4:3) or 13.33x7.5 (16:9) depending on template
        # We'll just insert it covering the slide
        
        slide_width = prs.slide_width
        slide_height = prs.slide_height
        
        if os.path.exists(generated_image_path):
            slide.shapes.add_picture(generated_image_path, 0, 0, slide_width, slide_height)
            # Clean up
            os.remove(generated_image_path)
        else:
            print("  Failed to generate image.")
