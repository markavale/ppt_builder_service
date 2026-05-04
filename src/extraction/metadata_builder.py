"""
MetadataBuilder - Build JSON output conforming to schema

Transforms extracted metadata into structured JSON format
with nanobanana-specific context for image generation.
"""

from typing import Dict, List, Any
from datetime import datetime
import json


class MetadataBuilder:
    """
    Builds JSON metadata output from extracted slide data.

    Usage:
        builder = MetadataBuilder()
        json_output = builder.build_slide_json(slide_metadata, theme, zones)
        manifest = builder.build_manifest_json(all_slides)
    """

    def __init__(self):
        self.version = "1.0.0"

    def build_slide_json(
        self,
        slide_metadata,
        theme: Dict,
        zones: List,
        data_bindings: Dict = None,
        pptx_filename: str = None
    ) -> Dict:
        """
        Build complete JSON for a single slide.

        Args:
            slide_metadata: SlideMetadata object
            theme: Theme dict from ThemeAnalyzer
            zones: List of ZoneMetadata objects
            data_bindings: Optional data bindings from DataMapper
            pptx_filename: Name of source PowerPoint file

        Returns:
            Dict conforming to JSON schema
        """
        data_bindings = data_bindings or {}

        # Build zones list
        zones_list = []
        for zone in zones:
            zone_dict = {
                'zone_id': zone.zone_id,
                'zone_index': zone.zone_index,
                'element_type': zone.element_type,
                'shape_name': zone.shape_name,
                'description': zone.description,
                'coordinates': zone.coordinates,
                'coordinates_emu': zone.coordinates_emu,
                'content': zone.content,
                'style': zone.style
            }

            # Add chart metadata if present
            if zone.chart_metadata:
                zone_dict['chart_metadata'] = zone.chart_metadata

            # Add data binding if available
            if zone.zone_id in data_bindings:
                zone_dict['data_binding'] = data_bindings[zone.zone_id]

            zones_list.append(zone_dict)

        # Build complete slide JSON
        slide_json = {
            'slide_id': slide_metadata.slide_id,
            'slide_number': slide_metadata.slide_number,
            'title': slide_metadata.title,
            'theme': theme,
            'dimensions': theme.get('dimensions', {}),
            'zones': zones_list,
            'placeholders': slide_metadata.placeholders,
            'semantic_description': self._generate_semantic_description(
                slide_metadata,
                zones
            ),
            'nanobanana_context': self.add_nanobanana_context(
                slide_metadata,
                zones
            ),
            'extraction_metadata': {
                'extracted_at': datetime.utcnow().isoformat() + 'Z',
                'source_file': pptx_filename or 'unknown',
                'extractor_version': self.version
            }
        }

        # Add errors/warnings if present
        if slide_metadata.errors:
            slide_json['errors'] = slide_metadata.errors
        if slide_metadata.warnings:
            slide_json['warnings'] = slide_metadata.warnings

        return slide_json

    def build_manifest_json(
        self,
        all_slides: List,
        pptx_filename: str,
        excel_filename: str = None,
        theme: Dict = None
    ) -> Dict:
        """
        Build master manifest JSON for all slides.

        Args:
            all_slides: List of SlideMetadata objects
            pptx_filename: PowerPoint filename
            excel_filename: Optional Excel filename
            theme: Optional global theme dict

        Returns:
            Master manifest dict
        """
        slides_summary = []

        for slide_meta in all_slides:
            summary = {
                'slide_id': slide_meta.slide_id,
                'slide_number': slide_meta.slide_number,
                'title': slide_meta.title,
                'metadata_file': f"metadata/{slide_meta.slide_id}_metadata.json",
                'image_file': f"images/{slide_meta.slide_id}.png",
                'placeholder_count': len(slide_meta.placeholders),
                'zone_count': len(slide_meta.zones)
            }

            # Count charts
            chart_count = sum(
                1 for zone in slide_meta.zones
                if zone.element_type == 'CHART'
            )
            if chart_count > 0:
                summary['chart_count'] = chart_count

            slides_summary.append(summary)

        manifest = {
            'project': {
                'name': 'PowerPoint Slide Extraction',
                'description': 'Metadata extracted for nanobanana image generation',
                'version': self.version
            },
            'source': {
                'powerpoint_file': pptx_filename,
                'excel_file': excel_filename,
                'total_slides': len(all_slides)
            },
            'slides': slides_summary,
            'extraction_info': {
                'extracted_at': datetime.utcnow().isoformat() + 'Z',
                'extractor_version': self.version,
                'total_zones_extracted': sum(len(s.zones) for s in all_slides)
            }
        }

        # Add theme if provided
        if theme:
            manifest['theme'] = {
                'global_fonts': theme.get('fonts', []),
                'color_palette': theme.get('color_palette', [])
            }

        return manifest

    def add_nanobanana_context(self, slide_metadata, zones: List) -> Dict:
        """
        Generate nanobanana-specific context for image generation.

        Args:
            slide_metadata: SlideMetadata object
            zones: List of ZoneMetadata objects

        Returns:
            Dict with nanobanana context
        """
        # Generate generation prompt
        prompt = self._create_generation_prompt(slide_metadata, zones)

        # Extract style references
        style_refs = self._extract_style_references(slide_metadata, zones)

        # Identify required elements
        required_elements = self._identify_required_elements(zones)

        return {
            'generation_prompt': prompt,
            'style_references': style_refs,
            'required_elements': required_elements
        }

    def _generate_semantic_description(self, slide_metadata, zones: List) -> str:
        """
        Generate human-readable description of slide content.

        Args:
            slide_metadata: SlideMetadata object
            zones: List of ZoneMetadata objects

        Returns:
            Semantic description string
        """
        # Start with title
        description = f"{slide_metadata.title}. "

        # Count element types
        text_count = sum(1 for z in zones if 'TEXT' in z.element_type)
        chart_count = sum(1 for z in zones if z.element_type == 'CHART')
        image_count = sum(1 for z in zones if z.element_type == 'PICTURE')

        # Describe content
        content_parts = []
        if text_count > 0:
            content_parts.append(f"{text_count} text element{'s' if text_count != 1 else ''}")
        if chart_count > 0:
            content_parts.append(f"{chart_count} chart{'s' if chart_count != 1 else ''}")
        if image_count > 0:
            content_parts.append(f"{image_count} image{'s' if image_count != 1 else ''}")

        if content_parts:
            description += f"Contains {', '.join(content_parts)}. "

        # Add key text snippets (first 2-3 text zones)
        text_zones = [z for z in zones if z.content.get('text')][:3]
        if text_zones:
            text_previews = []
            for zone in text_zones:
                text = zone.content.get('text', '')
                if text:
                    preview = text[:50] + "..." if len(text) > 50 else text
                    text_previews.append(f'"{preview}"')

            if text_previews:
                description += f"Key text: {', '.join(text_previews)}."

        return description.strip()

    def _create_generation_prompt(self, slide_metadata, zones: List) -> str:
        """
        Create AI generation prompt for recreating the slide.

        Args:
            slide_metadata: SlideMetadata object
            zones: List of ZoneMetadata objects

        Returns:
            Generation prompt string
        """
        # Determine slide type based on content
        slide_type = self._infer_slide_type(slide_metadata, zones)

        # Build prompt based on type
        if slide_type == 'dashboard':
            return self._create_dashboard_prompt(zones)
        elif slide_type == 'chart':
            return self._create_chart_prompt(zones)
        elif slide_type == 'title':
            return self._create_title_prompt(zones)
        else:
            return self._create_generic_prompt(slide_metadata, zones)

    def _infer_slide_type(self, slide_metadata, zones: List) -> str:
        """Infer the type of slide based on content"""
        # Check title for keywords
        title_lower = slide_metadata.title.lower()

        if any(kw in title_lower for kw in ['dashboard', 'metrics', 'kpi']):
            return 'dashboard'

        # Check for charts
        chart_count = sum(1 for z in zones if z.element_type == 'CHART')
        if chart_count > 0:
            return 'chart'

        # Check if title slide (minimal content)
        if len(zones) <= 3:
            return 'title'

        return 'content'

    def _create_dashboard_prompt(self, zones: List) -> str:
        """Create prompt for dashboard-style slides"""
        kpi_count = sum(
            1 for z in zones
            if z.content.get('text') and z.content['text'].replace('.', '').isdigit()
        )

        return (
            f"Create a professional KPI dashboard slide with {kpi_count} key metrics. "
            "Use a clean grid layout with large bold numbers and descriptive labels. "
            "Apply a corporate color scheme with consistent spacing and alignment."
        )

    def _create_chart_prompt(self, zones: List) -> str:
        """Create prompt for chart-heavy slides"""
        chart_zones = [z for z in zones if z.element_type == 'CHART']
        chart_types = [
            z.chart_metadata.get('chart_type', 'chart')
            for z in chart_zones
            if z.chart_metadata
        ]

        if chart_types:
            return (
                f"Create a data visualization slide featuring {', '.join(chart_types)}. "
                "Ensure charts are clearly labeled with titles and legends. "
                "Use professional color scheme and maintain visual hierarchy."
            )
        else:
            return (
                "Create a data visualization slide with charts and supporting text. "
                "Maintain professional styling and clear data presentation."
            )

    def _create_title_prompt(self, zones: List) -> str:
        """Create prompt for title slides"""
        return (
            "Create a clean title slide with centered heading and minimal text. "
            "Use professional typography and subtle design elements."
        )

    def _create_generic_prompt(self, slide_metadata, zones: List) -> str:
        """Create generic prompt for other slide types"""
        text_count = sum(1 for z in zones if z.content.get('text'))

        return (
            f"Create a professional slide titled '{slide_metadata.title}' "
            f"with {text_count} text elements. "
            "Maintain clear hierarchy, consistent styling, and professional appearance."
        )

    def _extract_style_references(self, slide_metadata, zones: List) -> List[str]:
        """Extract style keywords from slide content"""
        style_refs = []

        # Infer from title
        title_lower = slide_metadata.title.lower()
        if 'dashboard' in title_lower or 'metrics' in title_lower:
            style_refs.extend(['corporate dashboard', 'KPI cards', 'data visualization'])
        elif 'analysis' in title_lower or 'comparison' in title_lower:
            style_refs.extend(['business intelligence', 'comparative analysis'])
        elif 'timeline' in title_lower:
            style_refs.extend(['timeline visualization', 'chronological layout'])

        # Infer from content
        chart_count = sum(1 for z in zones if z.element_type == 'CHART')
        if chart_count > 0:
            style_refs.append('data charts')

        # Generic styles
        if not style_refs:
            style_refs.extend(['professional presentation', 'corporate style'])

        return list(set(style_refs))  # Remove duplicates

    def _identify_required_elements(self, zones: List) -> List[str]:
        """Identify required elements for the slide"""
        required = []

        # Text elements
        text_zones = [z for z in zones if z.content.get('text')]
        if text_zones:
            required.append(f"{len(text_zones)} text element{'s' if len(text_zones) != 1 else ''}")

        # Charts
        chart_zones = [z for z in zones if z.element_type == 'CHART']
        if chart_zones:
            required.append(f"{len(chart_zones)} chart{'s' if len(chart_zones) != 1 else ''}")

        # Images
        image_zones = [z for z in zones if z.element_type == 'PICTURE']
        if image_zones:
            required.append(f"{len(image_zones)} image{'s' if len(image_zones) != 1 else ''}")

        # Layout
        required.append("Consistent spacing and alignment")
        required.append("Professional color scheme")

        return required

    def save_json(self, data: Dict, output_path: str):
        """
        Save JSON data to file.

        Args:
            data: Dict to save
            output_path: Path to output file
        """
        import os
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
