"""
Tests for Data Ingestion and Star Schema.
"""

import pytest
import pandas as pd
import os
from pathlib import Path

from src.data.ingestion import DataIngestion
from src.data.schema import StarSchema


class TestDataIngestion:
    """Test suite for DataIngestion."""

    def test_data_ingestion_load_excel(self, sample_excel_path):
        """Verify Excel file is loaded correctly."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        assert isinstance(schema, StarSchema)
        assert schema.fact_coverage is not None
        assert len(schema.fact_coverage) > 0

    def test_star_schema_creation(self, sample_excel_path):
        """Verify Star Schema structure (fact + dimensions)."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        # Check all required components exist
        assert hasattr(schema, "fact_coverage")
        assert hasattr(schema, "dim_media")
        assert hasattr(schema, "dim_date")
        assert hasattr(schema, "dim_topic")

        # Check they are DataFrames
        assert isinstance(schema.fact_coverage, pd.DataFrame)
        assert isinstance(schema.dim_media, pd.DataFrame)
        assert isinstance(schema.dim_date, pd.DataFrame)
        assert isinstance(schema.dim_topic, pd.DataFrame)

    def test_dim_date_creation(self, sample_excel_path):
        """Verify date dimension is created correctly."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        dim_date = schema.dim_date

        # Check required columns
        assert "date_id" in dim_date.columns
        assert "month_name" in dim_date.columns
        assert "year" in dim_date.columns
        assert len(dim_date) > 0

    def test_dim_media_creation(self, sample_excel_path):
        """Verify media dimension is created correctly."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        dim_media = schema.dim_media

        # Check required columns
        assert "media_id" in dim_media.columns
        assert "outlet_name" in dim_media.columns
        assert len(dim_media) > 0

    def test_dim_topic_creation(self, sample_excel_path):
        """Verify topic dimension is created correctly."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        dim_topic = schema.dim_topic

        # Check required columns
        assert "topic_id" in dim_topic.columns
        assert "topic_name" in dim_topic.columns
        assert len(dim_topic) > 0

    def test_fact_table_creation(self, sample_excel_path):
        """Verify fact table with foreign keys."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        fact = schema.fact_coverage

        # Check required columns
        assert "date_id" in fact.columns
        assert "media_id" in fact.columns
        assert "topic_id" in fact.columns
        assert "reach" in fact.columns
        assert "sentiment_score" in fact.columns

        # Check foreign key relationships
        assert len(fact) > 0
        # Verify all foreign keys exist in dimensions
        assert all(fact["date_id"].isin(schema.dim_date["date_id"]))
        assert all(fact["media_id"].isin(schema.dim_media["media_id"]))
        assert all(fact["topic_id"].isin(schema.dim_topic["topic_id"]))

    def test_sentiment_score_mapping(self, sample_excel_path):
        """Verify sentiment mapping (Positive=1, Neutral=0, Negative=-1)."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()

        fact = schema.fact_coverage

        # Check sentiment_score values are in expected range
        assert fact["sentiment_score"].min() >= -1
        assert fact["sentiment_score"].max() <= 1
        assert fact["sentiment_score"].isin([-1, 0, 1]).all()

    def test_get_context_structure(self, sample_excel_path):
        """Verify context dictionary structure."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()
        context = schema.get_context()

        # Check required keys exist
        assert "monthly_stats" in context
        assert "summary_stats" in context
        assert "competitor_stats" in context
        assert "impact_highlights" in context
        assert "executive_main" in context
        assert "executive_split" in context

    def test_get_context_executive_data(self, sample_excel_path):
        """Verify executive summary data keys exist."""
        if not sample_excel_path:
            pytest.skip("Sample Excel file not found")

        ingestion = DataIngestion(sample_excel_path)
        schema = ingestion.load_data()
        context = schema.get_context()

        # Check executive_main structure
        exec_main = context["executive_main"]
        assert "title" in exec_main
        assert "body_text" in exec_main

        # Check executive_split structure
        exec_split = context["executive_split"]
        assert "title" in exec_split
        assert "body_text" in exec_split
        assert "summary_bullets" in exec_split
