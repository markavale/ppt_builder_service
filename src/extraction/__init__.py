"""
PowerPoint Metadata Extraction Module

Extracts comprehensive metadata from PowerPoint slides including:
- Slide content and layout
- Theme information (colors, fonts)
- Data bindings to Excel sources
- Zone definitions with normalized coordinates

For use with nanobanana image generation API.
"""

from .slide_extractor import SlideExtractor
from .theme_analyzer import ThemeAnalyzer
from .data_mapper import DataMapper
from .metadata_builder import MetadataBuilder

__all__ = [
    'SlideExtractor',
    'ThemeAnalyzer',
    'DataMapper',
    'MetadataBuilder',
]

__version__ = '1.0.0'
