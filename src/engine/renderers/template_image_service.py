import os
from pptx import Presentation
from PIL import Image, ImageDraw, ImageFont
from typing import Optional
import tempfile


class TemplateImageService:
    """
    Converts PowerPoint template slides to images for use with Gemini API.
    """

    def __init__(self, cache_dir: str = "data/cache/template_slides"):
        self.cache_dir = cache_dir
        os.makedirs(self.cache_dir, exist_ok=True)

    def get_template_slide_image(
        self, template_path: str, layout_index: int, layout_id: Optional[str] = None
    ) -> str:
        """
        Gets or generates an image of a template slide layout.

        Args:
            template_path: Path to the PPT template file
            layout_index: Index of the slide layout in the template
            layout_id: Optional layout ID for caching (uses index if not provided)

        Returns:
            Path to the cached/generated slide image
        """
        # Use layout_id for filename if provided, otherwise use index
        filename = f"{layout_id or f'layout_{layout_index}'}.png"
        cache_path = os.path.join(self.cache_dir, filename)

        # Return cached image if it exists
        if os.path.exists(cache_path):
            return cache_path

        # Generate image from template
        return self._convert_slide_to_image(template_path, layout_index, cache_path)

    def _convert_slide_to_image(
        self, template_path: str, layout_index: int, output_path: str
    ) -> str:
        """
        Converts a PowerPoint slide layout to an image.

        Note: python-pptx doesn't have built-in rendering. This implementation
        creates a visual representation of the slide structure.
        For production use, consider using LibreOffice headless mode or
        a dedicated PPTX-to-image conversion library.
        """
        try:
            prs = Presentation(template_path)

            if layout_index >= len(prs.slide_layouts):
                print(
                    f"Warning: Layout index {layout_index} out of range. Using layout 0."
                )
                layout_index = 0

            layout = prs.slide_layouts[layout_index]

            # Get slide dimensions (in EMUs, convert to pixels)
            # Standard PPT slide is 10x7.5 inches at 96 DPI = 960x720 pixels
            # Or 13.33x7.5 inches for 16:9 = 1280x720 pixels
            slide_width_emu = prs.slide_width or 9144000  # Default to 10 inches if None
            slide_height_emu = (
                prs.slide_height or 6858000
            )  # Default to 7.5 inches if None

            # Convert EMU to pixels (1 inch = 914400 EMU, assume 96 DPI)
            # So 1 EMU = 96/914400 inches = 1/9525 inches
            # At 96 DPI: pixels = EMU * 96 / 914400 = EMU / 9525
            width_px = int(slide_width_emu / 9525)
            height_px = int(slide_height_emu / 9525)

            # Create a blank image
            img = Image.new("RGB", (width_px, height_px), color=(255, 255, 255))
            draw = ImageDraw.Draw(img)

            # Try to render placeholders
            try:
                # Create a temporary slide to see placeholders
                temp_prs = Presentation(template_path)
                temp_slide = temp_prs.slides.add_slide(layout)

                # Draw placeholder areas
                for shape in temp_slide.shapes:
                    if hasattr(shape, "left") and hasattr(shape, "top"):
                        left_px = int(shape.left / 9525)
                        top_px = int(shape.top / 9525)
                        width_shape_px = int(shape.width / 9525)
                        height_shape_px = int(shape.height / 9525)

                        # Draw placeholder rectangle
                        draw.rectangle(
                            [
                                left_px,
                                top_px,
                                left_px + width_shape_px,
                                top_px + height_shape_px,
                            ],
                            outline=(200, 200, 200),
                            width=2,
                        )

                        # Add placeholder text if available
                        if hasattr(shape, "text") and shape.text:
                            try:
                                # Try to use default font
                                font = ImageFont.load_default()
                                draw.text(
                                    (left_px + 5, top_px + 5),
                                    shape.text[:50],
                                    fill=(100, 100, 100),
                                    font=font,
                                )
                            except:
                                draw.text(
                                    (left_px + 5, top_px + 5),
                                    shape.text[:50],
                                    fill=(100, 100, 100),
                                )

            except Exception as e:
                print(f"Warning: Could not render slide placeholders: {e}")
                # Draw a simple grid to show it's a template
                for i in range(0, width_px, 100):
                    draw.line([(i, 0), (i, height_px)], fill=(240, 240, 240))
                for i in range(0, height_px, 100):
                    draw.line([(0, i), (width_px, i)], fill=(240, 240, 240))

            # Save the image
            img.save(output_path)
            print(f"Generated template slide image: {output_path}")
            return output_path

        except Exception as e:
            print(f"Error converting slide to image: {e}")
            # Create a fallback placeholder image
            return self._create_placeholder_image(output_path, 1920, 1080)

    def _create_placeholder_image(
        self, output_path: str, width: int = 1920, height: int = 1080
    ) -> str:
        """Creates a placeholder image if conversion fails."""
        img = Image.new("RGB", (width, height), color=(245, 245, 245))
        draw = ImageDraw.Draw(img)

        # Draw a simple border
        draw.rectangle([0, 0, width - 1, height - 1], outline=(200, 200, 200), width=5)

        # Add text
        try:
            font = ImageFont.load_default()
            text = "Template Slide Placeholder"
            bbox = draw.textbbox((0, 0), text, font=font)
            text_width = bbox[2] - bbox[0]
            text_height = bbox[3] - bbox[1]
            draw.text(
                ((width - text_width) // 2, (height - text_height) // 2),
                text,
                fill=(150, 150, 150),
                font=font,
            )
        except:
            draw.text((width // 2, height // 2), "Template Slide", fill=(150, 150, 150))

        img.save(output_path)
        return output_path

    def convert_actual_slide_to_image(
        self, pptx_path: str, slide_index: int, output_path: str
    ) -> str:
        """
        Convert an actual PowerPoint slide (not layout) to PNG image.

        This extends the existing functionality to work with actual slides
        from a presentation, not just slide layouts.

        Args:
            pptx_path: Path to PowerPoint file
            slide_index: Index of slide to convert (0-based)
            output_path: Path where PNG should be saved

        Returns:
            Path to generated PNG file

        Usage:
            service = TemplateImageService()
            image_path = service.convert_actual_slide_to_image(
                "presentation.pptx",
                2,  # Convert slide 3 (0-indexed)
                "output/slide_003.png"
            )
        """
        try:
            prs = Presentation(pptx_path)

            if slide_index >= len(prs.slides):
                print(
                    f"Warning: Slide index {slide_index} out of range. "
                    f"Presentation has {len(prs.slides)} slides."
                )
                return self._create_placeholder_image(output_path)

            slide = prs.slides[slide_index]

            # Get slide dimensions
            slide_width_emu = prs.slide_width or 9144000
            slide_height_emu = prs.slide_height or 6858000

            # Convert EMU to pixels (1 EMU = 1/9525 pixels at 96 DPI)
            width_px = int(slide_width_emu / 9525)
            height_px = int(slide_height_emu / 9525)

            # Create blank image
            img = Image.new("RGB", (width_px, height_px), color=(255, 255, 255))
            draw = ImageDraw.Draw(img)

            # Try to render slide background
            try:
                # For now, just use white background
                # In future, could extract actual background color/image
                pass
            except:
                pass

            # Render all shapes on the slide
            for shape in slide.shapes:
                try:
                    if hasattr(shape, "left") and hasattr(shape, "top"):
                        left_px = int(shape.left / 9525)
                        top_px = int(shape.top / 9525)
                        width_shape_px = int(shape.width / 9525)
                        height_shape_px = int(shape.height / 9525)

                        # Draw shape rectangle
                        draw.rectangle(
                            [
                                left_px,
                                top_px,
                                left_px + width_shape_px,
                                top_px + height_shape_px,
                            ],
                            outline=(200, 200, 200),
                            width=2,
                        )

                        # Add text if available
                        if hasattr(shape, "text") and shape.text:
                            try:
                                font = ImageFont.load_default()
                                # Truncate long text
                                text_to_draw = shape.text[:100]
                                draw.text(
                                    (left_px + 5, top_px + 5),
                                    text_to_draw,
                                    fill=(50, 50, 50),
                                    font=font,
                                )
                            except:
                                pass
                except Exception as e:
                    # Skip shapes that cause errors
                    print(f"Warning: Could not render shape: {e}")
                    continue

            # Save the image
            os.makedirs(os.path.dirname(output_path), exist_ok=True)
            img.save(output_path)
            print(f"Generated slide image: {output_path}")
            return output_path

        except Exception as e:
            print(f"Error converting slide to image: {e}")
            return self._create_placeholder_image(output_path)
