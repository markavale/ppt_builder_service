"""
SlideExtractor - Core extraction logic for PowerPoint slides

Extracts metadata from PowerPoint slides including shapes, positions,
text content, formatting, and chart information.
"""

from dataclasses import dataclass, field
from typing import List, Dict, Optional, Any
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt
import os


@dataclass
class ZoneMetadata:
    """Metadata for a single zone/shape on a slide"""
    zone_id: str
    zone_index: int
    element_type: str
    shape_name: str
    description: str
    coordinates: Dict[str, float]
    coordinates_emu: Dict[str, int]
    content: Dict[str, Any]
    style: Dict[str, Any] = field(default_factory=dict)
    chart_metadata: Optional[Dict[str, Any]] = None


@dataclass
class SlideMetadata:
    """Complete metadata for a single slide"""
    slide_id: str
    slide_number: int
    title: str
    zones: List[ZoneMetadata] = field(default_factory=list)
    placeholders: List[Dict[str, str]] = field(default_factory=list)
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


class SlideExtractor:
    """
    Extracts metadata from PowerPoint slides.

    Usage:
        extractor = SlideExtractor("presentation.pptx")
        all_slides = extractor.extract_all_slides()
        slide_3 = extractor.extract_slide(2)  # 0-indexed
    """

    def __init__(self, pptx_path: str):
        """
        Initialize with PowerPoint file path.

        Args:
            pptx_path: Path to PowerPoint file
        """
        if not os.path.exists(pptx_path):
            raise FileNotFoundError(f"PowerPoint file not found: {pptx_path}")

        self.pptx_path = pptx_path
        self.presentation = Presentation(pptx_path)
        self.slide_width = self.presentation.slide_width
        self.slide_height = self.presentation.slide_height

    def extract_all_slides(self) -> List[SlideMetadata]:
        """
        Extract metadata from all slides.

        Returns:
            List of SlideMetadata objects
        """
        all_slides = []
        for i, slide in enumerate(self.presentation.slides):
            try:
                slide_meta = self.extract_slide(i)
                all_slides.append(slide_meta)
            except Exception as e:
                # Create minimal metadata with error
                slide_meta = SlideMetadata(
                    slide_id=f"slide_{i+1:03d}",
                    slide_number=i + 1,
                    title=f"Slide {i + 1}",
                    errors=[f"Failed to extract slide: {str(e)}"]
                )
                all_slides.append(slide_meta)

        return all_slides

    def extract_slide(self, slide_index: int) -> SlideMetadata:
        """
        Extract metadata from a single slide.

        Args:
            slide_index: 0-based slide index

        Returns:
            SlideMetadata object
        """
        if slide_index >= len(self.presentation.slides):
            raise IndexError(f"Slide index {slide_index} out of range")

        slide = self.presentation.slides[slide_index]
        slide_meta = SlideMetadata(
            slide_id=f"slide_{slide_index + 1:03d}",
            slide_number=slide_index + 1,
            title=self._extract_slide_title(slide)
        )

        # Extract all shapes as zones
        for shape_index, shape in enumerate(slide.shapes):
            try:
                zone = self._extract_shape_metadata(shape, shape_index, slide)
                slide_meta.zones.append(zone)

                # Track placeholders separately
                if "Placeholder_" in shape.name:
                    slide_meta.placeholders.append({
                        "name": shape.name,
                        "type": zone.element_type,
                        "linked_to_zone": zone.zone_id
                    })

            except Exception as e:
                slide_meta.warnings.append(
                    f"Failed to extract shape {shape_index}: {str(e)}"
                )

        return slide_meta

    def _extract_slide_title(self, slide) -> str:
        """Extract slide title if available"""
        try:
            if slide.shapes.title and hasattr(slide.shapes.title, 'text'):
                title = slide.shapes.title.text.strip()
                if title:
                    return title
        except:
            pass

        # Fallback: look for first text shape
        for shape in slide.shapes:
            if hasattr(shape, 'text') and shape.text.strip():
                return shape.text.strip()[:50]

        return f"Untitled Slide"

    def _extract_shape_metadata(self, shape, shape_index: int, slide) -> ZoneMetadata:
        """
        Extract metadata from a single shape.

        Args:
            shape: pptx shape object
            shape_index: Index of shape on slide
            slide: Parent slide object

        Returns:
            ZoneMetadata object
        """
        # Generate zone ID
        zone_id = self._generate_zone_id(shape, shape_index)

        # Get shape type
        element_type = self._get_shape_type(shape)

        # Extract coordinates
        coords = self._get_normalized_coordinates(shape)
        coords_emu = self._get_emu_coordinates(shape)

        # Extract content
        content = self._extract_content(shape)

        # Extract style
        style = self._extract_style(shape)

        # Generate description
        description = self._generate_description(shape, content)

        # Create zone metadata
        zone = ZoneMetadata(
            zone_id=zone_id,
            zone_index=shape_index,
            element_type=element_type,
            shape_name=shape.name,
            description=description,
            coordinates=coords,
            coordinates_emu=coords_emu,
            content=content,
            style=style
        )

        # Extract chart metadata if chart
        if shape.shape_type == MSO_SHAPE_TYPE.CHART:
            zone.chart_metadata = self._extract_chart_metadata(shape)

        return zone

    def _generate_zone_id(self, shape, shape_index: int) -> str:
        """Generate a meaningful zone ID"""
        # Try to extract semantic name from shape name or text
        name = shape.name.lower().replace(" ", "_")

        # If placeholder pattern, use it
        if "placeholder" in name:
            return name

        # Otherwise create semantic name
        text = ""
        if hasattr(shape, 'text'):
            text = shape.text[:20].lower().replace(" ", "_")

        if text:
            return f"zone_{shape_index}_{text[:15]}"
        else:
            return f"zone_{shape_index}_{name[:15]}"

    def _get_shape_type(self, shape) -> str:
        """Identify shape type"""
        shape_type_map = {
            MSO_SHAPE_TYPE.AUTO_SHAPE: "AUTO_SHAPE",
            MSO_SHAPE_TYPE.CHART: "CHART",
            MSO_SHAPE_TYPE.PICTURE: "PICTURE",
            MSO_SHAPE_TYPE.PLACEHOLDER: "PLACEHOLDER",
            MSO_SHAPE_TYPE.GROUP: "GROUP",
            MSO_SHAPE_TYPE.TEXT_BOX: "TEXT_BOX",
            MSO_SHAPE_TYPE.TABLE: "TABLE",
        }

        shape_type = shape_type_map.get(shape.shape_type, "UNKNOWN")

        # Further refine for placeholders
        if hasattr(shape, 'text') and shape.text:
            if shape_type in ["PLACEHOLDER", "AUTO_SHAPE", "TEXT_BOX"]:
                shape_type = "TEXT_PLACEHOLDER"

        return shape_type

    def _get_normalized_coordinates(self, shape) -> Dict[str, float]:
        """
        Get normalized coordinates (0-1 range) relative to slide dimensions.

        Returns:
            Dict with x, y, w, h in range 0.0-1.0
        """
        return {
            "x": round(shape.left / self.slide_width, 4),
            "y": round(shape.top / self.slide_height, 4),
            "w": round(shape.width / self.slide_width, 4),
            "h": round(shape.height / self.slide_height, 4)
        }

    def _get_emu_coordinates(self, shape) -> Dict[str, int]:
        """
        Get coordinates in EMU (English Metric Units).

        Returns:
            Dict with left, top, width, height in EMU
        """
        return {
            "left": shape.left,
            "top": shape.top,
            "width": shape.width,
            "height": shape.height
        }

    def _extract_content(self, shape) -> Dict[str, Any]:
        """Extract text and placeholder content from shape"""
        content = {}

        # Extract text
        if hasattr(shape, 'text'):
            content['text'] = shape.text.strip()

        # Track placeholder name if present
        if "Placeholder_" in shape.name:
            content['placeholder_name'] = shape.name

        return content

    def _extract_style(self, shape) -> Dict[str, Any]:
        """Extract style information (fonts, colors, alignment)"""
        style = {}

        # Extract text formatting if text frame exists
        if hasattr(shape, 'text_frame'):
            text_frame = shape.text_frame

            # Get font info from first run in first paragraph
            if text_frame.paragraphs:
                paragraph = text_frame.paragraphs[0]

                # Paragraph alignment
                if paragraph.alignment is not None:
                    alignment_map = {
                        1: "left",
                        2: "center",
                        3: "right",
                        4: "justify"
                    }
                    style['alignment'] = alignment_map.get(paragraph.alignment, "left")

                # Font info from runs
                if paragraph.runs:
                    run = paragraph.runs[0]
                    font = run.font

                    font_info = {}

                    if font.name:
                        font_info['name'] = font.name

                    if font.size:
                        font_info['size'] = int(font.size.pt)

                    if font.bold is not None:
                        font_info['bold'] = font.bold

                    if font.italic is not None:
                        font_info['italic'] = font.italic

                    # Try to extract color
                    try:
                        if font.color and font.color.rgb:
                            rgb = font.color.rgb
                            font_info['color'] = f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
                            font_info['rgb'] = [rgb[0], rgb[1], rgb[2]]
                    except:
                        pass

                    if font_info:
                        style['font'] = font_info

        # Extract fill style if available
        if hasattr(shape, 'fill'):
            try:
                fill = shape.fill
                if fill.type is not None:
                    fill_info = {}

                    # Fill type
                    fill_type_map = {
                        1: "solid",
                        2: "gradient",
                        3: "pattern",
                        4: "picture",
                        5: "background"
                    }
                    fill_info['type'] = fill_type_map.get(fill.type, "unknown")

                    # Solid color fill
                    if fill.type == 1:  # SOLID
                        try:
                            rgb = fill.fore_color.rgb
                            fill_info['color'] = f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
                        except:
                            pass

                    if fill_info:
                        style['fill'] = fill_info
            except:
                pass

        return style

    def _extract_chart_metadata(self, shape) -> Dict[str, Any]:
        """Extract chart-specific metadata"""
        chart_meta = {}

        try:
            chart = shape.chart

            # Chart type
            if hasattr(chart, 'chart_type'):
                chart_meta['chart_type'] = chart.chart_type.name

            # Chart title
            if hasattr(chart, 'has_title') and chart.has_title:
                try:
                    chart_meta['title'] = chart.chart_title.text_frame.text
                except:
                    pass

            # Legend
            if hasattr(chart, 'has_legend'):
                chart_meta['has_legend'] = chart.has_legend

            # Series count
            if hasattr(chart, 'series'):
                chart_meta['series_count'] = len(chart.series)

                # Extract series info
                series_list = []
                for series in chart.series:
                    series_info = {
                        'name': series.name if hasattr(series, 'name') else None
                    }
                    if hasattr(series, 'values'):
                        series_info['values_count'] = len(series.values)
                    series_list.append(series_info)

                chart_meta['series'] = series_list

        except Exception as e:
            chart_meta['error'] = f"Failed to extract chart metadata: {str(e)}"

        return chart_meta

    def _generate_description(self, shape, content: Dict[str, Any]) -> str:
        """Generate human-readable description of the shape"""
        shape_type = self._get_shape_type(shape)
        text = content.get('text', '')

        if text:
            text_preview = text[:50] + "..." if len(text) > 50 else text
            return f"{shape_type} containing: {text_preview}"
        elif shape_type == "CHART":
            return f"Chart visualization"
        elif shape_type == "PICTURE":
            return f"Image element"
        else:
            return f"{shape_type} element"
