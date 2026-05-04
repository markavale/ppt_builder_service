import os
from dataclasses import dataclass
from typing import List, Optional
import pandas as pd

@dataclass
class StarSchema:
    """
    Holds the Fact and Dimension tables.
    """
    fact_coverage: pd.DataFrame
    dim_media: pd.DataFrame
    dim_date: pd.DataFrame
    dim_topic: pd.DataFrame
    
    def get_context(self) -> dict:
        """
        Returns a dictionary of aggregated DataFrames for the renderer.
        """
        context = {}
        
        # Monthly Stats
        monthly = self.fact_coverage.merge(self.dim_date, on='date_id')
        monthly_stats = monthly.groupby('month_name').agg({
            'reach': 'sum',
            'sentiment_score': 'mean'
        }).reset_index()
        context['monthly_stats'] = monthly_stats
        
        # Summary Stats (Single values)
        context['summary_stats'] = {
            'total_reach': f"{self.fact_coverage['reach'].sum():,.0f}",
            'sentiment_score': f"{self.fact_coverage['sentiment_score'].mean():.2f}"
        }
        
        # Competitor Stats (Mock logic for now, assuming 'Content' contains competitor info or just top outlets)
        # Using Media Outlet as proxy for "Competitor" or "Brand" analysis
        top_media = self.fact_coverage.merge(self.dim_media, on='media_id')
        top_competitor = top_media.groupby('outlet_name')['reach'].sum().idxmax()
        context['competitor_stats'] = {
            'top_competitor': top_competitor
        }
        
        # Impact Highlights (for AI Gen)
        # Just taking the latest high reach event
        latest_high_reach = self.fact_coverage.sort_values('reach', ascending=False).iloc[0]
        context['impact_highlights'] = {
            'brand_name': os.getenv("BRAND_NAME", "Brand"),
            'sentiment': "Positive" if latest_high_reach['sentiment_score'] > 0 else "Negative"
        }
        
        # Executive Summary (Layered)
        total_reach = self.fact_coverage['reach'].sum()
        avg_sentiment = self.fact_coverage['sentiment_score'].mean()
        
        context['executive_main'] = {
            'title': "Executive Summary: Jan 2025",
            'body_text': f"Overall performance was strong with a total reach of {total_reach:,.0f}. Sentiment remained balanced at {avg_sentiment:.2f}."
        }

        context['executive_split'] = {
            'title': "Projected Growth",
            'body_text': "The left side demonstrates the clear visual hierarchy we are aiming for. The data on the right complements the abstract imagery.",
            'summary_bullets': f"• Total Reach: {total_reach:,.0f}\n• Sentiment: {avg_sentiment:.2f}\n• Top Media: {top_competitor}"
        }
        
        return context
