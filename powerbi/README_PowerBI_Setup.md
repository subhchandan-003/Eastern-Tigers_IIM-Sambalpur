# Insightify — Power BI Dashboard Setup Guide
## Dynamic Restaurant Analytics Dashboard for Bangalore

---

## Quick Start (Two Options)

### Option A: Open the PBIT Template (Fastest)
1. Double-click **`Insightify_Dashboard.pbit`** (requires Power BI Desktop)
2. When prompted, click **"Load"** to connect to the data files
3. If data doesn't load automatically, update the CSV file paths in **Transform Data → Source** for each table
4. Import the theme: **View → Themes → Browse for themes → select `Insightify_PowerBI_Theme.json`**
5. Drag the pre-defined DAX measures onto the placeholder visuals

### Option B: Build from Scratch (Full Control)
Follow the step-by-step guide below.

---

## Step-by-Step Dashboard Build

### 1. Data Import
1. Open **Power BI Desktop**
2. **Get Data → Text/CSV** → Select `powerbi/data/Fact_Restaurants.csv`
3. Repeat for: `Dim_Location.csv`, `Dim_RestaurantType.csv`, `Dim_ServiceType.csv`, `Summary_TopChains.csv`
4. Click **Transform Data** → verify column types match the Power Query M code in `PowerQuery_M_Code.m`

### 2. Relationships (Model View)
Create these relationships in **Model View**:
| From Table | From Column | To Table | To Column | Cardinality |
|---|---|---|---|---|
| Fact_Restaurants | location | Dim_Location | location | Many-to-One |
| Fact_Restaurants | restaurant_type | Dim_RestaurantType | restaurant_type | Many-to-One |
| Fact_Restaurants | service_type | Dim_ServiceType | service_type | Many-to-One |

Set **Cross Filter Direction = Both** for all relationships.

### 3. Import Theme
**View → Themes → Browse for themes** → Select `Insightify_PowerBI_Theme.json`

### 4. Sort Columns
In **Data View**, set "Sort by Column" for:
- `rating_category` → sort by `rating_category_sort`
- `cost_category` → sort by `cost_category_sort`
- `cuisine_diversity` → sort by `cuisine_diversity_sort`
- `engagement_level` → sort by `engagement_level_sort`

### 5. Add DAX Measures
Open `DAX_Measures.dax` and add each measure:
**Table Tools → New Measure → paste measure → Enter**

---

## Page-by-Page Visual Specifications

### PAGE 1: Executive Overview
**Header:** Dark teal banner (#1B6B93) with white title text

| Visual | Type | Position | Data Fields |
|---|---|---|---|
| Total Restaurants | Card | Top-left | `[Total Restaurants]` |
| Avg Rating | Card | Top row | `[Average Rating]` |
| Avg Cost | Card | Top row | `[Average Cost for Two]` |
| Online Order % | Card | Top row | `[Online Order %]` |
| High Rated % | Card | Top row | `[High Rated %]` |
| Total Votes | Card | Top row | `[Total Votes]` |
| Location Filter | Slicer (Dropdown) | Below KPIs | `location` |
| Restaurant Type Filter | Slicer (Dropdown) | Below KPIs | `restaurant_type` |
| Online Order Filter | Slicer (Dropdown) | Below KPIs | `online_order` |
| Top Restaurants | Clustered Bar | Left-center | Axis: `restaurant_name`, Values: `[Total Votes]` (Top N = 10) |
| Online Split | Donut Chart | Right-top | Legend: `online_order`, Values: `[Total Restaurants]` |
| Location Treemap | Treemap | Right-bottom | Group: `location`, Values: `[Total Restaurants]` |

### PAGE 2: Market & Pricing Dynamics
**Header:** Dark green banner (#264653)

| Visual | Type | Data Fields | Notes |
|---|---|---|---|
| Cost vs Rating | Scatter Chart | X: `cost_for_two`, Y: `rating`, Details: `restaurant_name` | Add trend line |
| Cost by Location | Clustered Bar | Axis: `location`, Values: `[Average Cost for Two]` | Sort descending |
| Online Price | Clustered Column | Axis: `online_order`, Values: `[Average Cost for Two]` | Compare Yes vs No |
| Cost Distribution | Donut | Legend: `cost_category`, Values: `[Total Restaurants]` | |
| Location Slicer | Slicer | `location` | |
| Type Slicer | Slicer | `restaurant_type` | |

### PAGE 3: Popularity & Engagement
**Header:** Coral banner (#E76F51)

| Visual | Type | Data Fields | Notes |
|---|---|---|---|
| Votes vs Rating | Scatter Chart | X: `num_votes`, Y: `rating`, Details: `restaurant_name` | Add trend line |
| Cuisine vs Rating | Clustered Column | Axis: `cuisine_diversity`, Values: `[Average Rating]` | Sort by sort column |
| Rating Distribution | Clustered Column | Axis: `rating_category`, Values: `[Total Restaurants]` | Shows bell curve |
| Engagement Donut | Donut | Legend: `engagement_level`, Values: `[Total Restaurants]` | |

### PAGE 4: Geographical Trends
**Header:** Teal banner (#2EC4B6)

| Visual | Type | Data Fields | Notes |
|---|---|---|---|
| Foodie Hubs | Clustered Bar | Axis: `location`, Values: `[High Rated Count]` | Sort desc, add `[High Rated %]` as tooltip |
| Indiranagar Services | Pie Chart | Legend: `service_type`, Values: `[Total Restaurants]` | Filter: location = Indiranagar |
| Location × Service | Matrix | Rows: `location`, Columns: `service_type`, Values: `[Total Restaurants]` | Apply conditional formatting (background color scale) |

### PAGE 5: Operational Insights
**Header:** Amber banner (#F4A261)

| Visual | Type | Data Fields | Notes |
|---|---|---|---|
| Booking vs Votes | Clustered Column | Axis: `table_booking`, Values: `[Avg Votes]` | Compare Yes vs No |
| Chain Consistency | Clustered Bar (TopChains) | Axis: `restaurant_name`, Values: `avg_rating`, `rating_std` | From Summary_TopChains table |
| Rating by Type | Clustered Bar | Axis: `restaurant_type`, Values: `[Average Rating]` | Sort descending |
| Data Explorer | Table | `restaurant_name`, `location`, `rating`, `cost_for_two`, `num_votes` | Enable drill-through |

---

## Key Data Insights (Pre-Computed)

| Metric | Value |
|---|---|
| Total Restaurants | 844 |
| Average Rating | 3.49 |
| Average Cost for Two | ₹1332 |
| Online Ordering | 49% |
| High Rated (4.0+) | 35% |
| Cost ↔ Rating Correlation | -0.010 (weak) |
| Votes ↔ Rating Correlation | 0.014 (near-zero) |

---

## Pro Tips for a Polished Dashboard

1. **Dynamic Title**: Create a card with the `[Dashboard Title]` measure — it updates based on slicer selections
2. **Conditional Formatting**: On bar charts, use the `[Rating Color]` measure for data bar colors
3. **Tooltips**: Add `[Average Rating]`, `[Average Cost for Two]`, `[Total Votes]` as tooltip fields on all charts
4. **Bookmarks**: Create bookmarks for "All Data", "High Rated Only", "Budget Restaurants" views
5. **Navigation**: Add buttons with bookmark actions for page navigation
6. **Drill-through**: Enable drill-through on Page 5's table for per-restaurant detail
7. **Mobile Layout**: Create a phone layout version under View → Mobile Layout

---

## Files Generated

| File | Purpose |
|---|---|
| `Insightify_Dashboard.pbit` | Power BI Template — open in PBI Desktop |
| `Insightify_PowerBI_Theme.json` | Custom theme — import via View → Themes |
| `DAX_Measures.dax` | All DAX measures — copy into PBI |
| `PowerQuery_M_Code.m` | Power Query code — reference for data import |
| `data/Fact_Restaurants.csv` | Main fact table (enriched) |
| `data/Dim_Location.csv` | Location dimension with pre-computed stats |
| `data/Dim_RestaurantType.csv` | Restaurant type dimension |
| `data/Dim_ServiceType.csv` | Service type dimension |
| `data/Summary_TopChains.csv` | Top 10 chains analysis |
| `data/Summary_Location_ServiceType.csv` | Cross-tab for heatmap |
