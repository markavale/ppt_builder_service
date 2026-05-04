from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from ...config import SlideConfig
from .base import RenderStrategy
import os

class LayeredCompositionStrategy(RenderStrategy):
    def __init__(self, background_service, layout_manifest: dict):
        self.background_service = background_service
        self.layouts = {l['id']: l for l in layout_manifest.get('layouts', [])}

    def render(self, slide_config: SlideConfig, data_context: dict, prs: Presentation):
        print(f"Rendering Layered Slide: {slide_config.title}")
        
        # 1. Resolve Layout
        layout_id = slide_config.layout_index # We'll repurpose layout_index or add a new field. 
        # Actually proper way is to add 'layout_id' to SlideConfig, but for now let's assume valid ID is passed as string in layout_index 
        # OR we can assume slide_config.layout_index is an integer index into our manifest if that's how it's set up.
        # Let's support looking up by ID if possible, or fallback to first layout.
        
        layout_def = None
        if isinstance(layout_id, str) and layout_id in self.layouts:
            layout_def = self.layouts[layout_id]
        else:
            # Fallback or integer index
            # This is a bit hacky, but robust for prototype
            keys = list(self.layouts.keys())
            if isinstance(layout_id, int) and 0 <= layout_id < len(keys):
                 layout_def = self.layouts[keys[layout_id]]
            else:
                 layout_def = list(self.layouts.values())[0] # Default
                 
        # 2. Get Background
        bg_path = self.background_service.generate_background(
            layout_def['id'], 
            layout_def.get('background_prompt', {})
        )
        
        # 3. Create Slide (Blank Layout)
        slide_layout = prs.slide_layouts[6] 
        slide = prs.slides.add_slide(slide_layout)
        
        # 4. Insert Background
        slide_width = prs.slide_width
        slide_height = prs.slide_height
        if os.path.exists(bg_path):
            pic = slide.shapes.add_picture(bg_path, 0, 0, slide_width, slide_height)
            # Send to back (by moving to 0 index? Native pptx objects are ordered by creation usually)
            # Actually, since it's the first shape added, it IS at the back.
        
        # 5. Get Data
        data = data_context.get(slide_config.data_key, {})
        
        # 6. Render Zones
        for zone in layout_def.get('zones', []):
            self._render_zone(slide, zone, data, slide_width, slide_height)

    def _render_zone(self, slide, zone, data, slide_width, slide_height):
        # Calculate Dimensions
        coords = zone['coordinates']
        x = slide_width * coords['x']
        y = slide_height * coords['y']
        w = slide_width * coords['w']
        h = slide_height * coords['h']
        
        # Create Text Box
        txBox = slide.shapes.add_textbox(x, y, w, h)
        tf = txBox.text_frame
        tf.word_wrap = True
        
        # Content binding
        key = zone.get('data_binding')
        text_content = ""
        if key and key in data:
            text_content = str(data[key])
        else:
            text_content = "Placeholder" # Debug
            
        p = tf.paragraphs[0]
        p.text = text_content
        
        # Styling
        style = zone.get('style', {})
        if 'font' in style:
            p.font.name = style['font']
        if 'size' in style:
            p.font.size = Pt(style['size'])
        if 'bold' in style:
            p.font.bold = style['bold']
        if 'color' in style:
            # Hex to RGB
            c = style['color']
            p.font.color.rgb = RGBColor.from_string(c)
        if 'align' in style:
            if style['align'] == 'CENTER':
                p.alignment = PP_ALIGN.CENTER
            elif style['align'] == 'RIGHT':
                p.alignment = PP_ALIGN.RIGHT
            else:
                p.alignment = PP_ALIGN.LEFT
