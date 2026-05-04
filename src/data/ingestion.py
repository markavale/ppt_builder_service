import pandas as pd
from .schema import StarSchema

class DataIngestion:
    def __init__(self, file_path: str):
        self.file_path = file_path

    def load_data(self) -> StarSchema:
        """
        Reads the raw Excel file and transforms it into a Star Schema.
        """
        raw_df = pd.read_excel(self.file_path)
        
        # Ensure Date is datetime
        raw_df['Date'] = pd.to_datetime(raw_df['Date'])
        
        # Create Dimensions
        
        # Dim Date
        dates = raw_df[['Date']].drop_duplicates().reset_index(drop=True)
        dates['date_id'] = dates.index
        dates['month_name'] = dates['Date'].dt.month_name()
        dates['year'] = dates['Date'].dt.year
        dim_date = dates
        
        # Dim Media
        media_col = 'Source' if 'Source' in raw_df.columns else 'Media Outlet'
        media = raw_df[[media_col]].drop_duplicates().reset_index(drop=True)
        media['media_id'] = media.index
        media.rename(columns={media_col: 'outlet_name'}, inplace=True)
        dim_media = media
        
        # Dim Topic (Content)
        topics = raw_df[['Content']].drop_duplicates().reset_index(drop=True)
        topics['topic_id'] = topics.index
        topics.rename(columns={'Content': 'topic_name'}, inplace=True)
        dim_topic = topics
        
        # Fact Table
        fact = raw_df.copy()
        fact = fact.merge(dim_date[['Date', 'date_id']], on='Date')
        fact = fact.merge(dim_media[['outlet_name', 'media_id']], left_on=media_col, right_on='outlet_name')
        fact = fact.merge(dim_topic[['topic_name', 'topic_id']], left_on='Content', right_on='topic_name')
        
        # Sentiment Score Mapping
        sentiment_map = {'Positive': 1, 'Neutral': 0, 'Negative': -1}
        fact['sentiment_score'] = fact['Sentiment'].map(sentiment_map)
        
        # Clean Fact Table
        fact_coverage = fact[['date_id', 'media_id', 'topic_id', 'Reach', 'sentiment_score']]
        fact_coverage.rename(columns={'Reach': 'reach'}, inplace=True)
        
        return StarSchema(
            fact_coverage=fact_coverage,
            dim_media=dim_media,
            dim_date=dim_date,
            dim_topic=dim_topic
        )
