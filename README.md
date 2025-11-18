# Nutrient Bioaccumulator Database

## Overview

This repository contains tools for processing and accessing plant bioaccumulator data for fertilizer formulation. Bioaccumulator plants are species that naturally concentrate specific nutrients in their tissues, making them valuable sources for organic fertilizers and soil amendments.

## What is a Bioaccumulator Plant?

Bioaccumulator plants (also called hyperaccumulators or dynamic accumulators) can extract minerals from deep in the soil and concentrate them in their leaves, stems, and roots. When these plants are composted or used as mulch, they release these nutrients back into the topsoil, enriching it naturally.

## Data Structure

### Input Data Format

The source data is an Excel file (`Nutrient Bio Accumulators.xlsx`) containing multiple sheets, where each sheet represents a specific nutrient:

- **Nitrogen (N)**
- **Phosphorus (P)**
- **Potassium (K)**
- **Calcium (Ca)**
- **Magnesium (Mg)**
- **Sulfur (S)**
- **Iron (Fe)**
- **And other micronutrients...**

Each sheet contains columns:
- **Plant Name**: Common or scientific name of the bioaccumulator plant
- **Min**: Minimum concentration of the nutrient (%)
- **Max**: Maximum concentration of the nutrient (%)
- **Additional metadata**: Growth conditions, harvest timing, etc.

### Output Data Format

The processed data combines all sheets into a single dataset with columns:
- `Plant Name`
- `Min. [Nutrient]` - Minimum concentration for each nutrient
- `Max. [Nutrient]` - Maximum concentration for each nutrient
- Additional plant characteristics

## Usage

### For Python Scripts

```python
import pandas as pd

# Read the processed bioaccumulator data
df = pd.read_excel('Nutrient_Bioaccumulator_combined_data.xlsx')

# Find plants high in nitrogen
nitrogen_accumulators = df[df['Max. Nitrogen'] > 3.0]

# Find plants that accumulate multiple nutrients
multi_nutrient = df[
    (df['Max. Nitrogen'] > 2.0) &
    (df['Max. Phosphorus'] > 0.5)
]
```

### For AI Agents

AI agents can access this data to:

1. **Recommend fertilizer plants**: Based on nutrient deficiencies
2. **Create cover crop mixes**: Combine multiple bioaccumulators for balanced nutrition
3. **Design compost recipes**: Select plants to achieve target NPK ratios
4. **Plan crop rotations**: Incorporate bioaccumulators to restore specific nutrients

## AI Agent Integration

### Query Examples

**Q: "I need to increase nitrogen in my soil. What plants should I grow?"**

The AI should query plants with high `Max. Nitrogen` values (>2.5%).

**Q: "Create a fertilizer formulation with NPK ratio 5-3-4"**

The AI should:
1. Search for plants with appropriate N, P, K concentrations
2. Calculate mixing ratios to achieve target NPK
3. Consider plant availability and growth characteristics

**Q: "What bioaccumulator can I use for iron deficiency?"**

The AI should filter for plants with high `Max. Iron` values.

## Data Schema

See `bioaccumulator_schema.json` for the complete data structure definition.

## Key Files

- `BioAccumulatorXlsPageMerger.py` - Converts multi-sheet Excel to combined format
- `bioaccumulator_api.py` - API wrapper for programmatic access
- `bioaccumulator_schema.json` - JSON schema definition
- `examples/` - Sample data and query examples

## Fertilizer Formulation Guidelines

### Basic Principles

1. **NPK Ratios**: Most fertilizers are rated by their NPK ratio (Nitrogen-Phosphorus-Potassium)
   - Balanced: 10-10-10 or 5-5-5
   - High nitrogen (leafy growth): 10-5-5
   - High phosphorus (flowering): 5-10-5
   - High potassium (fruiting): 5-5-10

2. **Calculation Method**:
   - Determine target NPK ratio
   - Select bioaccumulator plants with appropriate concentrations
   - Calculate weight percentages needed to achieve ratio
   - Account for moisture content (dry weight vs. fresh weight)

3. **Application Rates**:
   - Typical application: 2-4 lbs per 100 sq ft
   - Adjust based on crop needs and soil test results

### Example Formulations

See `FORMULATION_GUIDE.md` for detailed examples.

## Installation

```bash
pip install -r requirements.txt
```

## Running the Processor

```bash
# Update the file path in the script
python BioAccumulatorXlsPageMerger.py
```

## API Usage

```python
from bioaccumulator_api import BioaccumulatorDB

# Initialize database
db = BioaccumulatorDB('Nutrient_Bioaccumulator_combined_data.xlsx')

# Find plants for specific nutrients
nitrogen_plants = db.find_by_nutrient('Nitrogen', min_value=2.0)

# Create formulation
formulation = db.create_formulation(
    target_npk=(5, 3, 4),
    available_plants=['Comfrey', 'Clover', 'Kelp']
)

# Get plant details
plant_info = db.get_plant_info('Comfrey')
```

## Contributing

This project is licensed under Apache 2.0. Contributions welcome!

## For AI Model Training

This dataset is ideal for:
- Training recommendation systems for organic farming
- Building fertilizer formulation calculators
- Creating agricultural planning assistants
- Developing permaculture design tools

### Recommended Prompts for AI Agents

```
System: You are an agricultural advisor with access to a bioaccumulator plant database.
Use this data to recommend plants and formulations for soil improvement and fertilization.

Context: The database contains plants that concentrate specific nutrients. Each plant
has min/max concentration values for various nutrients (N, P, K, Ca, Mg, Fe, etc.).

Task: [User's fertilizer/soil amendment question]
```

## References

- Dynamic Accumulators: [Link to research]
- Nutrient Requirements by Crop: [Link to guidelines]
- Organic Fertilizer Standards: [Link to standards]

## Support

For questions or issues, please open a GitHub issue.
