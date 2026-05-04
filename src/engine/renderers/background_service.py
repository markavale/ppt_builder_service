import os
import shutil
from typing import Optional
from dotenv import load_dotenv
import google.generativeai as genai
from PIL import Image, ImageDraw

load_dotenv()

class BackgroundService:
    def __init__(self, cache_dir: str = "data/cache/backgrounds"):
        self.cache_dir = cache_dir
        os.makedirs(self.cache_dir, exist_ok=True)
        
        # Configure Gemini
        self.api_key = os.getenv("GEMINI_API_KEY")
        if self.api_key:
            genai.configure(api_key=self.api_key)
        else:
            print("Warning: GEMINI_API_KEY not found in .env")

        self._ensure_placeholders()

    def _ensure_placeholders(self):
        # Create a couple of dummy images if they don't exist
        try:
            # Blue abstract
            img_blue = Image.new('RGB', (1920, 1080), color=(10, 20, 50))
            d_blue = ImageDraw.Draw(img_blue)
            d_blue.rectangle([(0,0), (960, 1080)], fill=(30, 60, 150)) # Left side heavy
            img_blue.save(os.path.join(self.cache_dir, "split_vertical_right_text.png"))
            
            # White minimal
            img_white = Image.new('RGB', (1920, 1080), color=(250, 250, 250))
            d_white = ImageDraw.Draw(img_white)
            d_white.rectangle([(0,0), (1920, 50)], fill=(200, 200, 200)) # Top border
            img_white.save(os.path.join(self.cache_dir, "exec_summary_center.png"))
            
        except ImportError:
            print("PIL not found, skipping dummy image creation.")

    def generate_background(self, layout_id: str, prompt_config: dict, force_new: bool = False) -> str:
        """
        Generates or retrieves a background image.
        """
        filename = f"{layout_id}.png"
        path = os.path.join(self.cache_dir, filename)
        
        if os.path.exists(path) and not force_new:
            return path
        
        if self.api_key:
            try:
                print(f"Generating background with Gemini for layout: {layout_id}")
                return self._generate_with_gemini(prompt_config, path)
            except Exception as e:
                print(f"Gemini generation failed: {e}")
                # Fallback to existing or placeholder
        
        # Fallback if specific mock doesn't exist
        if os.path.exists(path):
            return path
            
        return os.path.join(self.cache_dir, "split_vertical_right_text.png")

    def _generate_with_gemini(self, prompt_config: dict, output_path: str) -> str:
        """
        Calls Gemini (Imagen) to generate the image.
        """
        prompt = prompt_config.get('base', '') + ", " + ", ".join(prompt_config.get('modifiers', []))
        prompt += ". " + prompt_config.get('composition_constraint', '')
        
        print(f"  Prompt: {prompt}")
        
        # Try Imagen 3 model first
        try:
            # Note: The google-generativeai library syntax for Imagen might vary.
            # We attempt the standard 'models/imagen-3.0-generate-001'
            model = genai.GenerativeModel('imagen-3.0-generate-001')
            result = model.generate_images(
                prompt=prompt,
                number_of_images=1,
                aspect_ratio="16:9"
            )
            # Validate result
            if result and result.images:
                result.images[0].save(output_path)
                print(f"  Image saved to {output_path}")
                return output_path
        except Exception as e:
            print(f"  Model 'imagen-3.0-generate-001' failed or not found: {e}")

        # Fallback to experimental or other endpoints if available (omitted for brevity)
        raise Exception("No suitable generation model found.") 
