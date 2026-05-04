from src.config import ConfigLoader
from src.data.ingestion import DataIngestion
from src.engine.router import PresentationRouter
import os

def main():
    print("Starting Media Coverage Report Generator...")
    
    # 1. Load Configuration
    config_path = 'slide_config.json'
    if not os.path.exists(config_path):
        print(f"Error: Config file not found at {config_path}")

    
    config = ConfigLoader.load(config_path)
    print(f"Loaded config for project: {config.project_name}")
    
    # 2. Ingest Data
    data_path = 'data/raw_data.xlsx'
    if not os.path.exists(data_path):
        print(f"Error: Data file not found at {data_path}")
        return
        
    ingestion = DataIngestion(data_path)
    schema = ingestion.load_data()
    data_context = schema.get_context()
    print("Data ingested successfully.")
    
    # 3. Initialize Router
    router = PresentationRouter(config)
    
    # 4. Generate Presentation
    output_path = 'output_presentation.pptx'
    router.generate_presentation(data_context, output_path)
    print("Done!")

if __name__ == "__main__":
    main()
