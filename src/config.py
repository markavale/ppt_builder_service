import json
from dataclasses import dataclass
from typing import List, Dict, Optional, Any
from decouple import config

GEMINI_API_KEY = config('GEMINI_API_KEY')


@dataclass
class SlideConfig:
    id: int
    title: str
    strategy: str
    data_key: str
    layout_index: Optional[int] = None
    layout_id: Optional[str] = None
    placeholders: Optional[Dict[str, str]] = None
    base_image_path: Optional[str] = None
    prompt_template: Optional[str] = None
    guidance_scale: Optional[float] = None

@dataclass
class ProjectConfig:
    project_name: str
    base_template_path: str
    slides: List[SlideConfig]

class ConfigLoader:
    @staticmethod
    def load(path: str) -> ProjectConfig:
        with open(path, 'r') as f:
            data = json.load(f)
        
        slides = []
        for s in data['slides']:
            slides.append(SlideConfig(**s))
            
        return ProjectConfig(
            project_name=data['project_name'],
            base_template_path=data['base_template_path'],
            slides=slides
        )
