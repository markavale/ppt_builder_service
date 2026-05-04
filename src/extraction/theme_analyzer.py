"""
ThemeAnalyzer - Extract theme and style information from PowerPoint

Extracts colors, fonts, backgrounds, and overall visual theme
from a PowerPoint presentation.
"""

from typing import Dict, List, Set, Optional, Tuple
from pptx import Presentation
from pptx.enum.dml import MSO_FILL


class ThemeAnalyzer:
    """
    Analyzes and extracts theme information from PowerPoint presentations.

    Usage:
        analyzer = ThemeAnalyzer()
        theme = analyzer.extract_theme(presentation)
        colors = analyzer.extract_color_palette(presentation)
    """

    def __init__(self):
        pass

    def extract_theme(self, presentation: Presentation) -> Dict:
        """
        Extract complete theme information from presentation.

        Args:
            presentation: pptx Presentation object

        Returns:
            Dict with theme information
        """
        theme = {
            'color_palette': self.extract_color_palette(presentation),
            'fonts': self.extract_fonts(presentation),
            'dimensions': {
                'width_emu': presentation.slide_width,
                'height_emu': presentation.slide_height,
                'width_px': int(presentation.slide_width / 9525),
                'height_px': int(presentation.slide_height / 9525),
                'aspect_ratio': self._calculate_aspect_ratio(
                    presentation.slide_width,
                    presentation.slide_height
                )
            }
        }

        return theme

    def extract_slide_theme(self, slide, presentation: Presentation) -> Dict:
        """
        Extract theme for a specific slide.

        Args:
            slide: pptx slide object
            presentation: pptx Presentation object

        Returns:
            Dict with slide-specific theme information
        """
        return {
            'background': self.extract_slide_background(slide),
            'color_scheme': self._extract_slide_colors(slide),
        }

    def extract_slide_background(self, slide) -> Dict:
        """
        Extract background information from a slide.

        Args:
            slide: pptx slide object

        Returns:
            Dict with background info
        """
        bg_info = {
            'type': 'unknown',
            'color': None
        }

        try:
            background = slide.background
            fill = background.fill

            if fill.type == MSO_FILL.SOLID:
                bg_info['type'] = 'solid'
                try:
                    rgb = fill.fore_color.rgb
                    bg_info['color'] = self._rgb_to_hex(rgb)
                    bg_info['rgb'] = [rgb[0], rgb[1], rgb[2]]
                except:
                    bg_info['color'] = '#FFFFFF'
                    bg_info['rgb'] = [255, 255, 255]

            elif fill.type == MSO_FILL.GRADIENT:
                bg_info['type'] = 'gradient'

            elif fill.type == MSO_FILL.PATTERNED:
                bg_info['type'] = 'pattern'

            elif fill.type == MSO_FILL.PICTURE:
                bg_info['type'] = 'image'

            elif fill.type == MSO_FILL.BACKGROUND:
                bg_info['type'] = 'background'

        except:
            # Default to white if can't extract
            bg_info['type'] = 'solid'
            bg_info['color'] = '#FFFFFF'
            bg_info['rgb'] = [255, 255, 255]

        return bg_info

    def extract_color_palette(self, presentation: Presentation) -> List[str]:
        """
        Extract all unique colors used in the presentation.

        Args:
            presentation: pptx Presentation object

        Returns:
            List of hex color codes
        """
        colors: Set[str] = set()

        for slide in presentation.slides:
            # Extract from slide background
            try:
                bg = self.extract_slide_background(slide)
                if bg.get('color'):
                    colors.add(bg['color'])
            except:
                pass

            # Extract from all shapes
            for shape in slide.shapes:
                # Text colors
                shape_colors = self._extract_shape_colors(shape)
                colors.update(shape_colors)

        # Return sorted list (most common first would be better,
        # but for now just sorted)
        return sorted(list(colors))

    def _extract_slide_colors(self, slide) -> Dict[str, str]:
        """Extract primary and secondary colors from a slide"""
        colors = set()

        for shape in slide.shapes:
            shape_colors = self._extract_shape_colors(shape)
            colors.update(shape_colors)

        # Convert to list and pick primary/secondary
        color_list = sorted(list(colors))

        color_scheme = {}
        if len(color_list) > 0:
            color_scheme['primary'] = color_list[0]
        if len(color_list) > 1:
            color_scheme['secondary'] = color_list[1]

        return color_scheme

    def _extract_shape_colors(self, shape) -> Set[str]:
        """Extract all colors from a shape"""
        colors = set()

        # Text colors
        if hasattr(shape, 'text_frame'):
            try:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        try:
                            if run.font.color and run.font.color.rgb:
                                rgb = run.font.color.rgb
                                colors.add(self._rgb_to_hex(rgb))
                        except:
                            pass
            except:
                pass

        # Fill colors
        if hasattr(shape, 'fill'):
            fill_color = self._extract_fill_color(shape.fill)
            if fill_color:
                colors.add(fill_color)

        # Line/border colors
        if hasattr(shape, 'line'):
            line_color = self._extract_line_color(shape.line)
            if line_color:
                colors.add(line_color)

        return colors

    def _extract_fill_color(self, fill) -> Optional[str]:
        """Extract color from fill object"""
        try:
            if fill.type == MSO_FILL.SOLID:
                rgb = fill.fore_color.rgb
                return self._rgb_to_hex(rgb)
        except:
            pass
        return None

    def _extract_line_color(self, line) -> Optional[str]:
        """Extract color from line object"""
        try:
            if line.fill.type == MSO_FILL.SOLID:
                rgb = line.fill.fore_color.rgb
                return self._rgb_to_hex(rgb)
        except:
            pass
        return None

    def extract_fonts(self, presentation: Presentation) -> List[str]:
        """
        Extract all unique font families used in presentation.

        Args:
            presentation: pptx Presentation object

        Returns:
            List of font family names
        """
        fonts: Set[str] = set()

        for slide in presentation.slides:
            for shape in slide.shapes:
                shape_fonts = self._extract_shape_fonts(shape)
                fonts.update(shape_fonts)

        return sorted(list(fonts))

    def _extract_shape_fonts(self, shape) -> Set[str]:
        """Extract font families from a shape"""
        fonts = set()

        if hasattr(shape, 'text_frame'):
            try:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
            except:
                pass

        return fonts

    def _rgb_to_hex(self, rgb: Tuple[int, int, int]) -> str:
        """
        Convert RGB tuple to hex color code.

        Args:
            rgb: Tuple of (r, g, b) values 0-255

        Returns:
            Hex color code like "#RRGGBB"
        """
        if hasattr(rgb, '__iter__') and len(rgb) >= 3:
            return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
        return "#000000"

    def _calculate_aspect_ratio(self, width_emu: int, height_emu: int) -> str:
        """Calculate aspect ratio (e.g., 16:9, 4:3)"""
        # Convert to pixels
        width_px = width_emu / 9525
        height_px = height_emu / 9525

        # Calculate ratio
        ratio = width_px / height_px

        # Common aspect ratios
        if abs(ratio - 16/9) < 0.1:
            return "16:9"
        elif abs(ratio - 4/3) < 0.1:
            return "4:3"
        elif abs(ratio - 16/10) < 0.1:
            return "16:10"
        else:
            return f"{ratio:.2f}:1"
