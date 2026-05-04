import streamlit as st
import pandas as pd
import os
import json
from src.config import ConfigLoader, SlideConfig
from src.data.ingestion import DataIngestion
from src.engine.router import PresentationRouter

st.set_page_config(page_title="Media Coverage Builder", layout="wide")


def main():
    st.title("Media Coverage Star Schema Builder")

    # Sidebar: Setup
    st.sidebar.header("Configuration")

    # 1. Data Upload
    uploaded_file = st.sidebar.file_uploader("Upload Raw Data (Excel)", type=["xlsx"])
    data_path = "data/raw_data.xlsx"

    if uploaded_file:
        # Save uploaded file
        with open(data_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        st.sidebar.success("File uploaded!")

    if not os.path.exists(data_path):
        st.warning("Please upload data or ensure 'data/raw_data.xlsx' exists.")
        return

    # 2. Load Data & Config
    try:
        ingestion = DataIngestion(data_path)
        schema = ingestion.load_data()
        data_context = schema.get_context()
        st.sidebar.success("Data Ingested Successfully")
    except Exception as e:
        st.error(f"Error loading data: {e}")
        return

    config_path = "slide_config.json"
    if not os.path.exists(config_path):
        st.error("Config file missing.")
        return

    config = ConfigLoader.load(config_path)

    # Main Area: Slide Preview & Edit
    st.header(f"Project: {config.project_name}")

    # Generate Button
    if st.button("Generate Full Presentation"):
        router = PresentationRouter(config)
        router.generate_presentation(data_context, "output_presentation.pptx")
        st.success("Presentation Generated! (Saved to output_presentation.pptx)")
        with open("output_presentation.pptx", "rb") as f:
            st.download_button("Download PPTX", f, "presentation.pptx")

    st.divider()

    # Slide Editor
    st.subheader("Interactive Slide Editor")

    slide_titles = [f"{s.id}: {s.title}" for s in config.slides]
    selected_slide_str = st.selectbox("Select Slide to Edit", slide_titles)
    selected_id = int(selected_slide_str.split(":")[0])

    selected_slide = next(s for s in config.slides if s.id == selected_id)

    # Load Layout Manifest
    manifest_path = "layout_manifest.json"
    layout_manifest = {}
    if os.path.exists(manifest_path):
        with open(manifest_path, "r") as f:
            layout_manifest = json.load(f)

    col1, col2 = st.columns([1, 1])

    with col1:
        st.markdown(f"**Strategy:** {selected_slide.strategy}")
        st.markdown(f"**Data Key:** `{selected_slide.data_key}`")

        # Edit Controls
        if selected_slide.strategy == "NATIVE":
            st.info("Native Slide: Editable Text Fields")
            if selected_slide.placeholders:
                for key, val in selected_slide.placeholders.items():
                    new_val = st.text_area(f"Placeholder: {key}", val)
                    # Update config in memory (not saving to file for this demo)
                    selected_slide.placeholders[key] = new_val

        elif selected_slide.strategy == "AI_GEN":
            st.info("AI Slide: Generative Prompt")
            new_prompt = st.text_area("Prompt Template", selected_slide.prompt_template)
            selected_slide.prompt_template = new_prompt

            if st.button("Regenerate Image"):
                # Mock regeneration
                st.toast("Regenerating image...")
                # In real app, call API here

        elif selected_slide.strategy == "LAYERED":
            st.info("Gemini-Powered Slide Generation: Template + Data → Complete Slide")

            layout_id = selected_slide.layout_id
            st.caption(f"Layout ID: {layout_id}")

            # Regenerate Slide with Gemini
            if st.button("Regenerate Slide with Gemini 🎲"):
                try:
                    from src.engine.renderers.template_image_service import (
                        TemplateImageService,
                    )
                    from src.engine.renderers.gemini_slide_generator import (
                        GeminiSlideGenerator,
                    )

                    template_service = TemplateImageService()
                    gemini_gen = GeminiSlideGenerator()

                    # Find layout definition
                    layout_def = next(
                        (
                            l
                            for l in layout_manifest.get("layouts", [])
                            if l["id"] == selected_slide.layout_id
                        ),
                        None,
                    )

                    if layout_def:
                        # Get template slide image
                        template_path = "data/templates/master.pptx"
                        template_slide_index = layout_def.get("template_slide_index", 0)
                        template_image_path = template_service.get_template_slide_image(
                            template_path, template_slide_index, layout_id
                        )

                        # Get data
                        slide_data = data_context.get(selected_slide.data_key, {})

                        # Generate slide
                        slide_id = f"{selected_slide.id}_{layout_id}"
                        with st.spinner("Generating slide with Gemini..."):
                            generated_path = gemini_gen.generate_slide(
                                template_image_path,
                                layout_def,
                                slide_data,
                                slide_id,
                                force_new=True,
                            )
                            st.success(f"Slide regenerated! Saved to: {generated_path}")
                            st.rerun()
                    else:
                        st.error("Layout definition not found.")
                except Exception as e:
                    st.error(f"Error regenerating slide: {e}")

            st.divider()
            st.subheader("Data Content")

            # Data Context Editing
            slide_data = data_context.get(selected_slide.data_key, {})
            if not slide_data:
                st.warning(f"No data found for key: {selected_slide.data_key}")
            else:
                for key, val in slide_data.items():
                    new_val = st.text_area(f"Data: {key}", str(val))
                    data_context[selected_slide.data_key][key] = new_val

    with col2:
        st.markdown("**Preview**")

        if selected_slide.strategy == "LAYERED":
            # Show Template and Generated Slide
            from src.engine.renderers.template_image_service import TemplateImageService
            from src.engine.renderers.gemini_slide_generator import GeminiSlideGenerator

            template_service = TemplateImageService()

            # Find layout definition
            layout_def = next(
                (
                    l
                    for l in layout_manifest.get("layouts", [])
                    if l["id"] == selected_slide.layout_id
                ),
                None,
            )

            if layout_def:
                try:
                    gemini_gen = GeminiSlideGenerator()

                    # Get template slide image
                    template_path = "data/templates/master.pptx"
                    template_slide_index = layout_def.get("template_slide_index", 0)
                    template_image_path = template_service.get_template_slide_image(
                        template_path, template_slide_index, selected_slide.layout_id
                    )

                    # Show template
                    if os.path.exists(template_image_path):
                        st.image(
                            template_image_path,
                            caption="Template Slide",
                            use_column_width=True,
                        )

                    # Get generated slide (if exists)
                    slide_data = data_context.get(selected_slide.data_key, {})
                    slide_id = f"{selected_slide.id}_{selected_slide.layout_id}"
                    generated_path = os.path.join(
                        "data/cache/generated_slides", f"{slide_id}.png"
                    )

                    if os.path.exists(generated_path):
                        st.image(
                            generated_path,
                            caption="Generated Slide (Gemini)",
                            use_column_width=True,
                        )
                    else:
                        st.info(
                            "No generated slide yet. Click 'Regenerate Slide with Gemini' to create one."
                        )

                    # Show zone metadata
                    st.markdown("#### Zone Definitions:")
                    for zone in layout_def.get("zones", []):
                        z_key = zone.get("data_binding")
                        z_val = data_context.get(selected_slide.data_key, {}).get(
                            z_key, "(Missing Binding)"
                        )
                        coords = zone.get("coordinates", {})
                        st.markdown(f"- **{zone['id']}** ({z_key}): `{z_val[:50]}...`")
                        st.caption(
                            f"  Position: ({coords.get('x', 0):.2f}, {coords.get('y', 0):.2f}), Size: {coords.get('w', 0):.2f} x {coords.get('h', 0):.2f}"
                        )

                except Exception as e:
                    st.error(f"Error loading preview: {e}")
                    st.info("Falling back to template-only preview")
                    if os.path.exists(template_image_path):
                        st.image(
                            template_image_path,
                            caption="Template Slide",
                            use_column_width=True,
                        )
            else:
                st.error("Layout definition not found.")

        elif selected_slide.strategy == "AI_GEN":
            img_path = selected_slide.base_image_path
            if img_path and os.path.exists(img_path):
                st.image(img_path, caption="Background / Generated Image")
            else:
                st.warning("Image not found.")
        else:
            # Mock preview for Native
            st.markdown("*(Native Slide Preview Placeholder)*")
            st.code(
                f"Title: {selected_slide.placeholders.get('title_shape', '')}\nBody: {selected_slide.placeholders.get('body_shape', '')}"
            )


if __name__ == "__main__":
    main()
