from abc import ABC, abstractmethod
from pptx import Presentation
from ...config import SlideConfig

class RenderStrategy(ABC):
    @abstractmethod
    def render(self, slide_config: SlideConfig, data_context: dict, prs: Presentation):
        """
        Renders a slide based on the configuration and data.
        """
        pass
