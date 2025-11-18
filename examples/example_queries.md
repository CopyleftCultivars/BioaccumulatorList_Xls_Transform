# Example Queries for AI Agents

This document provides example queries and expected responses for AI agents using the bioaccumulator database.

## Query 1: Find High Nitrogen Plants

**User Question**: "What plants should I grow to increase nitrogen in my soil?"

**AI Query Logic**:
```python
plants = filter(lambda p: p['nutrients']['nitrogen']['max'] >= 2.5, database)
sort(plants, key=lambda p: p['nutrients']['nitrogen']['average'], reverse=True)
```

**Expected Response**:
- Stinging Nettle (avg: 3.25% N)
- Red Clover (avg: 2.75% N)
- Alfalfa (avg: 2.5% N)

**Recommendation Format**:
"For nitrogen enrichment, I recommend:
1. **Stinging Nettle** - Highest nitrogen content (3.25%), also provides iron
2. **Red Clover** - Nitrogen-fixing legume (2.75%), easy to grow
3. **Alfalfa** - Deep-rooted (2.5%), brings up nutrients from subsoil"

---

## Query 2: Create Balanced NPK Fertilizer

**User Question**: "I need a balanced 5-5-5 fertilizer. What plant mix should I make?"

**AI Query Logic**:
1. Identify plants with complementary NPK profiles
2. Calculate mixing ratios to achieve 1:1:1 NPK ratio
3. Consider practical constraints (availability, ease of growth)

**Calculation Example**:
```
Target NPK: 5-5-5 (ratio 1:1:1)

Plant Selection:
- Comfrey: N=2.15%, P=0.5%, K=4.4% (ratio 4.3:1:8.8)
- Alfalfa: N=2.5%, P=0.55%, K=2.0% (ratio 4.5:1:3.6)
- Kelp: N=1.25%, P=0.2%, K=3.0% (ratio 6.25:1:15)

Mix Calculation:
40% Alfalfa (high N, moderate P&K)
30% Comfrey (high K)
30% Kelp (balanced, micronutrients)

Resulting NPK: ~1.95%, ~0.41%, ~3.1%
Ratio: 4.8:1:7.6 → Approximately 5-1-8

Adjust: Need more phosphorus
Add 10% bone meal or rock phosphate
```

**Expected Response**:
"For a balanced 5-5-5 fertilizer, mix:
- 40% Alfalfa meal (nitrogen source)
- 30% Comfrey (potassium boost)
- 20% Kelp (trace minerals)
- 10% Rock phosphate (phosphorus)

This creates an approximately balanced organic fertilizer with NPK near your target."

---

## Query 3: Address Specific Deficiency

**User Question**: "My tomatoes show iron deficiency (yellow leaves). What should I use?"

**AI Query Logic**:
```python
iron_sources = filter(lambda p: 'iron' in p['nutrients'] and
                      p['nutrients']['iron']['average'] >= 150, database)
```

**Expected Response**:
"For iron deficiency, use:
1. **Stinging Nettle** (250 ppm Fe) - Make nettle tea or add dried leaves to soil
2. **Kelp** (150 ppm Fe) - Also provides growth hormones and trace minerals

Application: Brew nettle tea (1 cup dried nettle per gallon, steep 24 hours) and apply as foliar spray or soil drench weekly until symptoms improve."

---

## Query 4: Seasonal Cover Crop Recommendation

**User Question**: "What cover crops should I plant in fall to improve soil for spring vegetables?"

**AI Query Logic**:
1. Filter for cold-hardy plants (zones 3-6)
2. Prioritize nitrogen fixers and multi-nutrient accumulators
3. Consider biomass yield and decomposition rate

**Expected Response**:
"For fall cover cropping:

**Main Crop** - Red Clover
- Hardy zones 3-8
- Fixes nitrogen (2.75% N)
- Overwinters in most climates
- Till under in early spring

**Mix Partners**:
- Alfalfa (deep roots, calcium)
- Winter rye (biomass, weed suppression)

**Spring Management**:
Cut and till 3-4 weeks before planting. This mix will add approximately 100-150 lbs nitrogen per acre."

---

## Query 5: Compost Activator Recipe

**User Question**: "How can I make a compost activator to speed decomposition?"

**AI Query Logic**:
1. Select high-nitrogen plants (compost activators need high N)
2. Consider easy availability and fast harvest
3. Recommend liquid or fresh application methods

**Expected Response**:
"Create a high-nitrogen compost activator:

**Recipe**:
- 5 lbs fresh Stinging Nettle (or 1 lb dried)
- 3 lbs fresh Comfrey
- 2 lbs Alfalfa meal
- 5 gallons water

**Method**:
1. Chop fresh plants roughly
2. Steep in water for 7-14 days, stirring daily
3. Strain and dilute 1:10 with water
4. Apply to compost pile layers

**Why it works**:
High nitrogen content (avg 2.5-3.25% N) feeds decomposer bacteria, accelerating breakdown of carbon-rich materials."

---

## Query 6: Multi-Season Planning

**User Question**: "I want to build soil fertility over 2 years without synthetic fertilizers. What's a plan?"

**AI Query Logic**:
1. Create rotation schedule with complementary bioaccumulators
2. Balance nutrients across seasons
3. Consider harvest timing and biomass yield
4. Plan for chop-and-drop or composting cycles

**Expected Response**:
"2-Year Soil Building Plan:

**Year 1 - Spring**:
- Plant Comfrey in dedicated patch (perennial, productive for years)
- Sow Red Clover as cover crop after early vegetables

**Year 1 - Summer**:
- Harvest Comfrey every 6 weeks, use as mulch
- Let clover establish

**Year 1 - Fall**:
- Till clover into soil (nitrogen boost)
- Plant Alfalfa in sections

**Year 2 - Spring**:
- Continue Comfrey harvests
- Use Alfalfa as chop-and-drop mulch
- Plant vegetables with high fertility

**Year 2 - Summer/Fall**:
- Maintain perennial accumulators
- Establish nettle patch in shaded area
- Create compost with plant materials

**Result**: Self-sustaining nutrient cycling system providing NPK and micronutrients indefinitely."

---

## Query 7: Container Garden Solution

**User Question**: "I only have containers. How can I use bioaccumulator plants?"

**Expected Response**:
"Container-Friendly Bioaccumulator Strategy:

**Grow**:
- Red Clover in small pots (compact, nitrogen-fixing)
- Comfrey in large containers (one 5-gallon bucket produces ~2 lbs dry matter/season)

**Use Methods**:
1. **Comfrey Tea**: Steep leaves in water 2 weeks, dilute 1:10, use as fertilizer
2. **Chop-and-Drop**: Layer fresh-cut leaves on container soil surface
3. **Mulch**: Dry leaves and use as slow-release fertilizer layer

**Schedule**:
- Harvest comfrey every 6 weeks
- Each harvest provides fertilizer for 10-15 containers
- Clover provides continuous nitrogen fixation"

---

## Expected Data Access Patterns

AI agents should be able to:

1. **Filter by nutrient**: `find_plants_by_nutrient(nutrient_name, min_concentration)`
2. **Calculate ratios**: `calculate_npk_ratio(plant_mix)`
3. **Recommend mixes**: `optimize_blend(target_npk, available_plants)`
4. **Seasonal filtering**: `filter_by_hardiness(zone_number)`
5. **Yield estimation**: `estimate_nutrient_yield(plant, area_sqm, harvests_per_year)`

## JSON API Response Format

```json
{
  "query": "nitrogen sources",
  "results": [
    {
      "plant": "Stinging Nettle",
      "nutrient_focus": "nitrogen",
      "concentration": {
        "value": 3.25,
        "unit": "percent",
        "type": "average"
      },
      "confidence": "high",
      "recommendation_priority": 1,
      "usage_tips": "Harvest before flowering, steep for liquid fertilizer"
    }
  ],
  "formulation": {
    "requested_npk": "5-5-5",
    "achieved_npk": "5.2-1.1-7.8",
    "ingredients": [
      {"plant": "Alfalfa", "percentage": 40},
      {"plant": "Comfrey", "percentage": 30},
      {"plant": "Kelp", "percentage": 20},
      {"plant": "Rock Phosphate", "percentage": 10}
    ],
    "notes": "Phosphorus may be lower than target; supplement with bone meal if needed"
  }
}
```
