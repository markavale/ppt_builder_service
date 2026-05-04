"""
DataMapper - Map Excel data fields to PowerPoint placeholders

Analyzes Excel data and infers which fields map to which
PowerPoint placeholders, creating data binding specifications.
"""

from typing import Dict, List, Optional, Any
import pandas as pd
import re
import os


class DataMapper:
    """
    Maps Excel data to PowerPoint placeholders.

    Usage:
        mapper = DataMapper("data.xlsx")
        bindings = mapper.infer_data_bindings(slide_metadata)
    """

    def __init__(self, excel_path: Optional[str] = None):
        """
        Initialize with optional Excel file path.

        Args:
            excel_path: Path to Excel file (optional)
        """
        self.excel_path = excel_path
        self.df = None
        self.excel_structure = None

        if excel_path and os.path.exists(excel_path):
            self._load_excel()

    def _load_excel(self):
        """Load and analyze Excel file"""
        try:
            # Read first sheet
            self.df = pd.read_excel(self.excel_path, sheet_name=0)
            self.excel_structure = self.analyze_excel_structure()
        except Exception as e:
            print(f"Warning: Could not load Excel file: {e}")
            self.df = None

    def analyze_excel_structure(self) -> Dict:
        """
        Analyze Excel file structure.

        Returns:
            Dict with column names, types, and sample values
        """
        if self.df is None:
            return {}

        structure = {
            'columns': list(self.df.columns),
            'row_count': len(self.df),
            'column_info': {}
        }

        for col in self.df.columns:
            structure['column_info'][col] = {
                'dtype': str(self.df[col].dtype),
                'non_null_count': int(self.df[col].count()),
                'sample_values': self.df[col].dropna().head(3).tolist()
            }

        return structure

    def infer_data_bindings(self, slide_metadata, slide_zones: List) -> Dict[str, Dict]:
        """
        Infer data bindings for zones based on content and Excel data.

        Args:
            slide_metadata: SlideMetadata object
            slide_zones: List of ZoneMetadata objects

        Returns:
            Dict mapping zone_id to data binding specification
        """
        bindings = {}

        if self.df is None:
            return bindings

        for zone in slide_zones:
            text_content = zone.content.get('text', '').strip()

            if text_content:
                # Try to match text to Excel data
                binding = self._match_content_to_data(text_content)
                if binding:
                    bindings[zone.zone_id] = binding

        return bindings

    def _match_content_to_data(self, content: str) -> Optional[Dict]:
        """
        Match content text to Excel calculations.

        Args:
            content: Text content from placeholder

        Returns:
            Data binding specification or None
        """
        if not content:
            return None

        # Parse numeric value
        parsed = self._parse_value_with_suffix(content)
        if parsed is None:
            return None

        numeric_value = parsed['value']

        # Try different aggregations to find match
        candidates = self._generate_calculation_candidates()

        for calc_name, calc_value in candidates:
            if calc_value is None:
                continue

            # Check if values match (within 1% tolerance)
            if abs(calc_value - numeric_value) / max(numeric_value, 1) < 0.01:
                return self._create_data_binding(
                    calc_name,
                    calc_value,
                    parsed['format']
                )

        return None

    def _generate_calculation_candidates(self) -> List[tuple]:
        """
        Generate possible calculations from Excel data.

        Returns:
            List of (calculation_name, calculated_value) tuples
        """
        if self.df is None:
            return []

        candidates = []

        # Count calculations
        if 'Headline' in self.df.columns:
            candidates.append((
                'COUNT(Headline)',
                float(self.df['Headline'].count())
            ))
            candidates.append((
                'COUNT(DISTINCT Headline)',
                float(self.df['Headline'].nunique())
            ))

        # Sum calculations for numeric columns
        numeric_cols = ['Reach', 'AVE', 'Engagement', 'PR Value']
        for col in numeric_cols:
            if col in self.df.columns:
                col_sum = self.df[col].sum()
                if pd.notna(col_sum):
                    candidates.append((f'SUM({col})', float(col_sum)))

        # Average calculations (only for numeric columns)
        if 'Sentiment' in self.df.columns or 'sentiment_score' in self.df.columns:
            col = 'sentiment_score' if 'sentiment_score' in self.df.columns else 'Sentiment'
            try:
                # Only compute mean if column is numeric or can be converted
                col_mean = pd.to_numeric(self.df[col], errors='coerce').mean()
                if pd.notna(col_mean):
                    candidates.append((f'AVG({col})', float(col_mean)))
            except:
                # Skip if column can't be converted to numeric
                pass

        return candidates

    def _parse_value_with_suffix(self, value_str: str) -> Optional[Dict]:
        """
        Parse numeric value with optional suffix (K, M, B).

        Args:
            value_str: String like "378" or "255.51M"

        Returns:
            Dict with numeric value and format, or None
        """
        if not value_str:
            return None

        # Clean the string
        clean_str = value_str.strip().replace(',', '')

        # Pattern: number optionally followed by K/M/B
        pattern = r'^([0-9]+\.?[0-9]*)\s*([KMB])?$'
        match = re.match(pattern, clean_str, re.IGNORECASE)

        if not match:
            return None

        number_str = match.group(1)
        suffix = match.group(2)

        try:
            base_value = float(number_str)
        except ValueError:
            return None

        # Apply multiplier
        multipliers = {
            'K': 1_000,
            'M': 1_000_000,
            'B': 1_000_000_000
        }

        multiplier = multipliers.get(suffix.upper(), 1) if suffix else 1
        final_value = base_value * multiplier

        # Determine format
        format_type = 'integer'
        if '.' in number_str:
            format_type = 'decimal'
        if suffix:
            format_type = f"decimal_{suffix.upper()}"

        return {
            'value': final_value,
            'format': format_type,
            'original': value_str
        }

    def _create_data_binding(self, calculation: str, value: float, format_type: str) -> Dict:
        """
        Create data binding specification.

        Args:
            calculation: Calculation formula (e.g., "COUNT(Headline)")
            value: Calculated value
            format_type: Display format type

        Returns:
            Data binding dict
        """
        # Parse calculation to extract field and aggregation
        agg_match = re.match(r'(\w+)\((.+)\)', calculation)

        if agg_match:
            aggregation = agg_match.group(1)
            field = agg_match.group(2)
        else:
            aggregation = None
            field = calculation

        binding = {
            'source': 'excel',
            'field': field,
            'calculation': calculation,
            'matched_value': value,
            'display_format': format_type
        }

        if aggregation:
            binding['aggregation'] = aggregation

        return binding

    def create_calculation_specs(self, slide_zones: List) -> List[Dict]:
        """
        Create calculation specifications for all zones.

        Args:
            slide_zones: List of ZoneMetadata objects

        Returns:
            List of calculation specifications
        """
        specs = []

        for zone in slide_zones:
            text = zone.content.get('text', '').strip()
            if not text:
                continue

            parsed = self._parse_value_with_suffix(text)
            if parsed:
                spec = {
                    'zone_id': zone.zone_id,
                    'value': text,
                    'numeric_value': parsed['value'],
                    'format': parsed['format'],
                    'data_binding': self._match_content_to_data(text)
                }
                specs.append(spec)

        return specs

    def get_excel_summary(self) -> Dict:
        """
        Get summary statistics from Excel data.

        Returns:
            Dict with summary statistics
        """
        if self.df is None:
            return {}

        summary = {
            'total_rows': len(self.df),
            'columns': list(self.df.columns)
        }

        # Calculate key metrics if columns exist
        if 'Headline' in self.df.columns:
            summary['total_mentions'] = int(self.df['Headline'].count())

        if 'Reach' in self.df.columns:
            summary['total_reach'] = float(self.df['Reach'].sum())

        if 'AVE' in self.df.columns:
            summary['total_ave'] = float(self.df['AVE'].sum())

        return summary
