import os
import json
import io
from typing import Dict, Optional
from dotenv import load_dotenv
import google.generativeai as genai
from PIL import Image

load_dotenv()


class GeminiSlideGenerator:
    """
    Generates slides using Gemini API by uploading template images with metadata and data.
    """

    def __init__(self, cache_dir: str = "data/cache/generated_slides"):
        self.cache_dir = cache_dir
        os.makedirs(self.cache_dir, exist_ok=True)

        # Configure Gemini
        self.api_key = os.getenv("GEMINI_API_KEY")
        if not self.api_key:
            raise ValueError("GEMINI_API_KEY not found in environment variables")

        genai.configure(api_key=self.api_key)
        self.model_name = "gemini-3-pro-image-preview"

        # Try to initialize the image generation model
        # Note: gemini-3-pro-image-preview may require google-genai package instead of google-generativeai
        # For now, we'll try both approaches
        self.model = None
        try:
            # Try with google-generativeai (current package)
            self.model = genai.GenerativeModel(self.model_name)
            print(f"Initialized {self.model_name} model")
        except Exception as e:
            print(
                f"Warning: Could not initialize {self.model_name} with google-generativeai: {e}"
            )
            # Try alternative initialization
            try:
                # Check if we can use the client API instead
                from google import genai as genai_client

                self.client = genai_client.Client(api_key=self.api_key)
                self.use_client_api = True
                print(f"Using google-genai client API for {self.model_name}")
            except ImportError:
                print("google-genai package not found. Falling back to gemini-1.5-pro")
                self.model = genai.GenerativeModel("gemini-1.5-pro")
                self.use_client_api = False
            except Exception as e2:
                print(f"Could not initialize client API: {e2}")
                self.model = genai.GenerativeModel("gemini-1.5-pro")
                self.use_client_api = False

    def generate_slide(
        self,
        template_image_path: str,
        layout_metadata: Dict,
        data_values: Dict,
        slide_id: str,
        force_new: bool = False,
    ) -> str:
        """
        Generates a slide image using Gemini API.

        Args:
            template_image_path: Path to the template slide image
            layout_metadata: Layout metadata from layout_manifest.json (zones, styles, etc.)
            data_values: Actual data values to fill in (from data_context)
            slide_id: Unique identifier for this slide (for caching)
            force_new: If True, regenerate even if cached version exists

        Returns:
            Path to the generated slide image
        """
        # Check cache first
        cache_path = os.path.join(self.cache_dir, f"{slide_id}.png")
        if os.path.exists(cache_path) and not force_new:
            return cache_path

        # Load template image
        if not os.path.exists(template_image_path):
            raise FileNotFoundError(f"Template image not found: {template_image_path}")

        template_image = Image.open(template_image_path)

        # Construct prompt
        prompt = self._build_prompt(layout_metadata, data_values)

        print(f"Generating slide {slide_id} with Gemini...")
        print(f"  Prompt: {prompt[:200]}...")

        try:
            # Generate slide using Gemini
            if hasattr(self, "use_client_api") and self.use_client_api:
                # Use google-genai client API
                from google.genai import types

                response = self.client.models.generate_content(
                    model=self.model_name,
                    contents=[template_image, prompt],
                    config=types.GenerateContentConfig(
                        response_modalities=["IMAGE"],
                        image_config=types.ImageConfig(
                            aspect_ratio="16:9",
                            image_size="2K",
                        ),
                    ),
                )
                generated_image = self._extract_image_from_client_response(response)
            else:
                # Use google-generativeai (standard API)
                response = self.model.generate_content([template_image, prompt])
                generated_image = self._extract_image_from_response(response)

            if generated_image:
                generated_image.save(cache_path)
                print(f"  Generated slide saved to: {cache_path}")
                return cache_path
            else:
                raise Exception("No image generated in response")

        except Exception as e:
            print(f"Error generating slide with Gemini: {e}")
            import traceback

            traceback.print_exc()
            # Fallback: return template image
            if os.path.exists(template_image_path):
                print(f"  Falling back to template image: {template_image_path}")
                return template_image_path
            raise

    def _build_prompt(self, layout_metadata: Dict, data_values: Dict) -> str:
        """
        Builds a structured prompt for Gemini with zone metadata and data values.
        """
        prompt_parts = []

        # Introduction
        prompt_parts.append(
            "Generate a professional PowerPoint slide based on the provided template image. "
            "Fill in the specified zones with the provided data while maintaining the template's "
            "visual style and layout."
        )

        # Zone definitions
        zones = layout_metadata.get("zones", [])
        if zones:
            prompt_parts.append("\n## Zone Definitions:")
            for zone in zones:
                zone_id = zone.get("id", "unknown")
                data_binding = zone.get("data_binding", "")
                coords = zone.get("coordinates", {})
                style = zone.get("style", {})

                zone_desc = f"- Zone '{zone_id}':"
                if data_binding:
                    zone_desc += f" Data binding: '{data_binding}'"
                if coords:
                    zone_desc += f" Position: ({coords.get('x', 0):.2f}, {coords.get('y', 0):.2f}), "
                    zone_desc += (
                        f"Size: {coords.get('w', 0):.2f} x {coords.get('h', 0):.2f}"
                    )
                if style:
                    font = style.get("font", "")
                    size = style.get("size", "")
                    color = style.get("color", "")
                    bold = style.get("bold", False)
                    style_desc = []
                    if font:
                        style_desc.append(f"font: {font}")
                    if size:
                        style_desc.append(f"size: {size}")
                    if color:
                        style_desc.append(f"color: #{color}")
                    if bold:
                        style_desc.append("bold")
                    if style_desc:
                        zone_desc += f" Style: {', '.join(style_desc)}"

                prompt_parts.append(zone_desc)

        # Data values
        prompt_parts.append("\n## Data to Fill:")
        for key, value in data_values.items():
            # Format the value nicely
            if isinstance(value, (list, dict)):
                value_str = json.dumps(value, indent=2)
            else:
                value_str = str(value)
            prompt_parts.append(f"- {key}: {value_str}")

        # Generation instructions
        generation_instructions = layout_metadata.get("generation_instructions", "")
        if generation_instructions:
            prompt_parts.append(f"\n## Additional Instructions:")
            prompt_parts.append(generation_instructions)
        else:
            prompt_parts.append(
                "\n## Instructions:"
                "Fill in each zone with the corresponding data value. "
                "Maintain the template's color scheme, fonts, and overall aesthetic. "
                "Ensure text is readable and properly aligned within each zone."
            )

        return "\n".join(prompt_parts)

    def _extract_image_from_response(self, response) -> Optional[Image.Image]:
        """
        Extracts image from google-generativeai API response.
        """
        try:
            # Try to get image from response (google-generativeai format)
            if hasattr(response, "candidates") and response.candidates:
                candidate = response.candidates[0]
                if hasattr(candidate, "content") and hasattr(
                    candidate.content, "parts"
                ):
                    for part in candidate.content.parts:
                        if hasattr(part, "inline_data"):
                            # Decode base64 image data
                            import base64

                            image_data = base64.b64decode(part.inline_data.data)
                            return Image.open(io.BytesIO(image_data))
                        elif hasattr(part, "mime_type") and part.mime_type.startswith(
                            "image/"
                        ):
                            # Handle image part
                            if hasattr(part, "data"):
                                return Image.open(io.BytesIO(part.data))

            # Try alternative: check for images attribute
            if hasattr(response, "images") and response.images:
                return response.images[0]

            print("Warning: Could not extract image from response")
            print(f"Response type: {type(response)}")
            if hasattr(response, "candidates"):
                print(f"Candidates: {len(response.candidates)}")
            return None

        except Exception as e:
            print(f"Error extracting image from response: {e}")
            import traceback

            traceback.print_exc()
            return None

    def _extract_image_from_client_response(self, response) -> Optional[Image.Image]:
        """
        Extracts image from google-genai client API response.
        """
        try:
            # google-genai client API format
            if hasattr(response, "parts"):
                for part in response.parts:
                    if hasattr(part, "inline_data") and part.inline_data is not None:
                        # Use as_image() method if available
                        if hasattr(part, "as_image"):
                            return part.as_image()
                        # Otherwise decode manually
                        import base64

                        image_data = base64.b64decode(part.inline_data.data)
                        return Image.open(io.BytesIO(image_data))

            print("Warning: Could not extract image from client response")
            return None

        except Exception as e:
            print(f"Error extracting image from client response: {e}")
            import traceback

            traceback.print_exc()
            return None
