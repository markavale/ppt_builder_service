from pptx import Presentation
from ...config import SlideConfig
from .base import RenderStrategy
import re

class NativeStrategy(RenderStrategy):
    def render(self, slide_config: SlideConfig, data_context: dict, prs: Presentation):
        print(f"Rendering Native Slide: {slide_config.title}")
        
        # Get Layout
        layout = prs.slide_layouts[slide_config.layout_index]
        slide = prs.slides.add_slide(layout)
        
        # Get Data
        data = data_context.get(slide_config.data_key, {})
        
        # Fill Placeholders
        if slide_config.placeholders:
            # Title
            if 'title_shape' in slide_config.placeholders:
                title_shape = slide.shapes.title
                if title_shape:
                    title_shape.text = slide_config.placeholders['title_shape']
            
            # Body/Content
            if 'body_shape' in slide_config.placeholders:
                # Find the body placeholder (usually index 1, but let's try to find it)
                # For simplicity, we assume the second placeholder is body if not title
                body_shape = None
                for shape in slide.placeholders:
                    if shape.placeholder_format.idx == 1:
                        body_shape = shape
                        break
                
                if body_shape:
                    text_template = slide_config.placeholders['body_shape']
                    # Simple format replacement
                    try:
                        body_shape.text = text_template.format(**data)
                    except KeyError as e:
                        print(f"Missing data key for placeholder: {e}")
                        body_shape.text = text_template # Fallback
