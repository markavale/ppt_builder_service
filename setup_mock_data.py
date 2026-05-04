import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
import os
from PIL import Image

def create_mock_data():
    data = {
        'Date': pd.date_range(start='2023-01-01', periods=10, freq='M'),
        'Media Outlet': ['TechCrunch', 'Forbes', 'Wired', 'The Verge', 'Bloomberg'] * 2,
        'Reach': [1500000, 2000000, 800000, 3000000, 5000000, 1600000, 2100000, 850000, 3100000, 5200000],
        'Sentiment': ['Positive', 'Neutral', 'Positive', 'Positive', 'Neutral', 'Positive', 'Negative', 'Positive', 'Neutral', 'Positive'],
        'Content': ['Launch of new product', 'CEO Interview', 'Review of features', 'Comparison with competitor', 'Market analysis'] * 2
    }
    df = pd.DataFrame(data)
    os.makedirs('data', exist_ok=True)
    df.to_excel('data/raw_data.xlsx', index=False)
    print("Created raw_data.xlsx")

def create_master_template():
    prs = Presentation()
    
    # Layout 0: Title Slide
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    title.text = "Master Template Title"
    
    # Layout 1: Title and Content
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    title.text = "Content Slide"
    
    os.makedirs('data/templates', exist_ok=True)
    prs.save('data/templates/master.pptx')
    print("Created master.pptx")
    
    # Create a dummy image for AI background
    img = Image.new('RGB', (1920, 1080), color = (73, 109, 137))
    img.save('data/templates/impact_bg.png')
    print("Created impact_bg.png")

if __name__ == "__main__":
    try:
        create_mock_data()
        create_master_template()
        print("Setup complete.")
    except Exception as e:
        print(f"Error: {e}")
