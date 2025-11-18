"""
Bioaccumulator Plant Database API

This module provides a clean API for AI agents and applications to query
the bioaccumulator plant database for fertilizer formulation and soil improvement.

Usage:
    from bioaccumulator_api import BioaccumulatorDB

    db = BioaccumulatorDB('data.xlsx')
    nitrogen_plants = db.find_by_nutrient('Nitrogen', min_value=2.5)
    formulation = db.create_formulation(target_npk=(5, 3, 4))
"""

import pandas as pd
import json
from typing import List, Dict, Tuple, Optional, Union
import numpy as np


class BioaccumulatorDB:
    """Main database interface for bioaccumulator plant data."""

    def __init__(self, data_file: str = None):
        """
        Initialize the database.

        Args:
            data_file: Path to Excel or CSV file with bioaccumulator data
        """
        self.df = None
        if data_file:
            self.load_data(data_file)

    def load_data(self, file_path: str):
        """Load data from Excel or CSV file."""
        if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
            self.df = pd.read_excel(file_path)
        elif file_path.endswith('.csv'):
            self.df = pd.read_csv(file_path)
        else:
            raise ValueError("File must be .xlsx, .xls, or .csv")

        # Clean column names
        self.df.columns = self.df.columns.str.strip()

        print(f"Loaded {len(self.df)} plant records")
        return self.df

    def get_available_nutrients(self) -> List[str]:
        """Get list of nutrients tracked in the database."""
        nutrients = []
        for col in self.df.columns:
            if 'Min.' in col or 'Max.' in col:
                nutrient = col.replace('Min. ', '').replace('Max. ', '')
                if nutrient not in nutrients:
                    nutrients.append(nutrient)
        return sorted(nutrients)

    def find_by_nutrient(
        self,
        nutrient: str,
        min_value: float = None,
        max_value: float = None,
        use_average: bool = True
    ) -> pd.DataFrame:
        """
        Find plants that accumulate a specific nutrient.

        Args:
            nutrient: Nutrient name (e.g., 'Nitrogen', 'Phosphorus')
            min_value: Minimum concentration threshold
            max_value: Maximum concentration threshold
            use_average: Use average of min/max instead of max only

        Returns:
            DataFrame of matching plants
        """
        min_col = f'Min. {nutrient}'
        max_col = f'Max. {nutrient}'

        if min_col not in self.df.columns or max_col not in self.df.columns:
            available = self.get_available_nutrients()
            raise ValueError(f"Nutrient '{nutrient}' not found. Available: {available}")

        # Calculate average concentration
        df_copy = self.df.copy()
        avg_col = f'Avg. {nutrient}'
        df_copy[avg_col] = (df_copy[min_col] + df_copy[max_col]) / 2

        # Filter by value
        result = df_copy
        if min_value is not None:
            if use_average:
                result = result[result[avg_col] >= min_value]
            else:
                result = result[result[max_col] >= min_value]

        if max_value is not None:
            if use_average:
                result = result[result[avg_col] <= max_value]
            else:
                result = result[min_col] <= max_value]

        # Sort by concentration (highest first)
        if use_average:
            result = result.sort_values(avg_col, ascending=False)
        else:
            result = result.sort_values(max_col, ascending=False)

        return result

    def get_plant_info(self, plant_name: str) -> Optional[Dict]:
        """
        Get detailed information about a specific plant.

        Args:
            plant_name: Name of the plant (partial match supported)

        Returns:
            Dictionary with plant information
        """
        # Try exact match first
        plant_col = 'Plant Name' if 'Plant Name' in self.df.columns else self.df.columns[0]

        matches = self.df[self.df[plant_col].str.contains(plant_name, case=False, na=False)]

        if len(matches) == 0:
            return None

        if len(matches) > 1:
            print(f"Warning: Multiple matches found for '{plant_name}'. Using first match.")

        plant_data = matches.iloc[0].to_dict()

        # Structure the nutrient data
        nutrients = {}
        for nutrient in self.get_available_nutrients():
            min_col = f'Min. {nutrient}'
            max_col = f'Max. {nutrient}'
            if min_col in plant_data and max_col in plant_data:
                min_val = plant_data[min_col]
                max_val = plant_data[max_col]
                if pd.notna(min_val) and pd.notna(max_val):
                    nutrients[nutrient] = {
                        'min': float(min_val),
                        'max': float(max_val),
                        'average': (float(min_val) + float(max_val)) / 2
                    }

        return {
            'name': plant_data[plant_col],
            'nutrients': nutrients
        }

    def calculate_npk(self, plant_name: str) -> Tuple[float, float, float]:
        """
        Calculate average NPK values for a plant.

        Args:
            plant_name: Name of the plant

        Returns:
            Tuple of (N, P, K) percentages
        """
        plant_info = self.get_plant_info(plant_name)
        if not plant_info:
            return (0, 0, 0)

        nutrients = plant_info['nutrients']
        n = nutrients.get('Nitrogen', {}).get('average', 0)
        p = nutrients.get('Phosphorus', {}).get('average', 0)
        k = nutrients.get('Potassium', {}).get('average', 0)

        return (n, p, k)

    def create_formulation(
        self,
        target_npk: Tuple[float, float, float],
        available_plants: List[str] = None,
        max_ingredients: int = 4
    ) -> Dict:
        """
        Create a fertilizer formulation to match target NPK ratio.

        Args:
            target_npk: Target NPK ratio (e.g., (5, 3, 4))
            available_plants: List of plant names to consider (None = all)
            max_ingredients: Maximum number of plants in formulation

        Returns:
            Dictionary with formulation details
        """
        # Normalize target NPK to ratios
        target_n, target_p, target_k = target_npk
        target_total = target_n + target_p + target_k
        target_ratios = (target_n/target_total, target_p/target_total, target_k/target_total)

        # Get available plants
        if available_plants is None:
            plant_col = 'Plant Name' if 'Plant Name' in self.df.columns else self.df.columns[0]
            available_plants = self.df[plant_col].dropna().tolist()

        # Calculate NPK for each plant
        plant_npk = {}
        for plant in available_plants:
            npk = self.calculate_npk(plant)
            if sum(npk) > 0:  # Only include plants with nutrient data
                plant_npk[plant] = npk

        if not plant_npk:
            return {
                'error': 'No plants with valid NPK data found',
                'target_npk': target_npk,
                'ingredients': []
            }

        # Simple greedy algorithm to find best combination
        # For production, consider using optimization algorithms
        best_formulation = self._greedy_formulation_search(
            plant_npk, target_ratios, max_ingredients
        )

        return best_formulation

    def _greedy_formulation_search(
        self,
        plant_npk: Dict[str, Tuple[float, float, float]],
        target_ratios: Tuple[float, float, float],
        max_ingredients: int
    ) -> Dict:
        """
        Greedy search for best plant combination.

        This is a simplified algorithm. For better results, consider:
        - Linear programming optimization
        - Genetic algorithms
        - Monte Carlo simulation
        """
        # Start with plant highest in most deficient nutrient
        # This is a placeholder - real implementation would be more sophisticated

        # For now, return a simple equal-weight combination
        plants = list(plant_npk.keys())[:max_ingredients]
        weight_each = 100.0 / len(plants)

        ingredients = []
        total_n, total_p, total_k = 0, 0, 0

        for plant in plants:
            n, p, k = plant_npk[plant]
            ingredients.append({
                'plant': plant,
                'percentage': round(weight_each, 1),
                'npk': {'n': n, 'p': p, 'k': k}
            })
            total_n += n * (weight_each / 100)
            total_p += p * (weight_each / 100)
            total_k += k * (weight_each / 100)

        # Calculate achieved NPK
        achieved_total = total_n + total_p + total_k
        if achieved_total > 0:
            achieved_ratios = (
                total_n / achieved_total,
                total_p / achieved_total,
                total_k / achieved_total
            )
        else:
            achieved_ratios = (0, 0, 0)

        # Calculate how close we got to target
        target_n, target_p, target_k = target_ratios
        error = abs(achieved_ratios[0] - target_n) + \
                abs(achieved_ratios[1] - target_p) + \
                abs(achieved_ratios[2] - target_k)

        return {
            'target_npk': f"{target_ratios[0]:.2f}-{target_ratios[1]:.2f}-{target_ratios[2]:.2f}",
            'achieved_npk': f"{achieved_ratios[0]:.2f}-{achieved_ratios[1]:.2f}-{achieved_ratios[2]:.2f}",
            'absolute_npk': f"{total_n:.2f}-{total_p:.2f}-{total_k:.2f}",
            'ingredients': ingredients,
            'match_quality': 1 - (error / 2),  # 0-1 score, 1 = perfect match
            'notes': 'This is a basic formulation. Consider adding mineral supplements for precise ratios.'
        }

    def search_by_keywords(self, keywords: List[str]) -> pd.DataFrame:
        """
        Search plant database by keywords.

        Args:
            keywords: List of search terms

        Returns:
            DataFrame of matching plants
        """
        plant_col = 'Plant Name' if 'Plant Name' in self.df.columns else self.df.columns[0]

        mask = pd.Series([False] * len(self.df))
        for keyword in keywords:
            mask |= self.df[plant_col].str.contains(keyword, case=False, na=False)

        return self.df[mask]

    def export_to_json(self, output_file: str = 'bioaccumulator_data.json'):
        """Export database to JSON format for AI agents."""
        data = {
            'metadata': {
                'version': '1.0',
                'record_count': len(self.df),
                'nutrients': self.get_available_nutrients()
            },
            'plants': []
        }

        plant_col = 'Plant Name' if 'Plant Name' in self.df.columns else self.df.columns[0]

        for idx, row in self.df.iterrows():
            plant = {
                'name': row[plant_col],
                'nutrients': {}
            }

            for nutrient in self.get_available_nutrients():
                min_col = f'Min. {nutrient}'
                max_col = f'Max. {nutrient}'
                if min_col in row and max_col in row:
                    min_val = row[min_col]
                    max_val = row[max_col]
                    if pd.notna(min_val) and pd.notna(max_val):
                        plant['nutrients'][nutrient.lower()] = {
                            'min': float(min_val),
                            'max': float(max_val),
                            'average': (float(min_val) + float(max_val)) / 2,
                            'unit': 'percent_dry_weight'
                        }

            if plant['nutrients']:  # Only include if has nutrient data
                data['plants'].append(plant)

        with open(output_file, 'w') as f:
            json.dump(data, f, indent=2)

        print(f"Exported {len(data['plants'])} plants to {output_file}")
        return output_file


# Convenience functions for quick access
def find_nitrogen_sources(db: BioaccumulatorDB, min_percentage: float = 2.0) -> pd.DataFrame:
    """Find plants high in nitrogen."""
    return db.find_by_nutrient('Nitrogen', min_value=min_percentage)


def find_potassium_sources(db: BioaccumulatorDB, min_percentage: float = 3.0) -> pd.DataFrame:
    """Find plants high in potassium."""
    return db.find_by_nutrient('Potassium', min_value=min_percentage)


def find_phosphorus_sources(db: BioaccumulatorDB, min_percentage: float = 0.5) -> pd.DataFrame:
    """Find plants high in phosphorus."""
    return db.find_by_nutrient('Phosphorus', min_value=min_percentage)


# Example usage
if __name__ == '__main__':
    # Example: Load database and query
    db = BioaccumulatorDB()

    # If you have a data file, load it:
    # db.load_data('Nutrient_Bioaccumulator_combined_data.xlsx')

    # Example queries:
    # nitrogen_plants = find_nitrogen_sources(db, min_percentage=2.5)
    # print(f"Found {len(nitrogen_plants)} high-nitrogen plants")

    # plant_info = db.get_plant_info('Comfrey')
    # print(json.dumps(plant_info, indent=2))

    # formulation = db.create_formulation(
    #     target_npk=(5, 3, 4),
    #     available_plants=['Comfrey', 'Clover', 'Alfalfa', 'Kelp']
    # )
    # print(json.dumps(formulation, indent=2))

    print("API module loaded. Create a BioaccumulatorDB instance to begin.")
