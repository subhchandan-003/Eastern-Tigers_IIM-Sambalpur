"""
Insightify — Power BI Dashboard Generator
==========================================
Generates all assets needed for a dynamic, beautifully designed Power BI dashboard:
  1. Star-schema data files (optimized for PBI relationships)
  2. Power BI Template (.pbit) with data model, DAX measures & report pages
  3. DAX Measures reference file
  4. Power Query M code
  5. Setup documentation

Run: python powerbi_dashboard.py
"""

import pandas as pd
import numpy as np
import json
import os
import zipfile
import uuid
import warnings
warnings.filterwarnings('ignore')

WORK_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(WORK_DIR)
OUTPUT_DIR = os.path.join(WORK_DIR, 'powerbi')
DATA_DIR = os.path.join(OUTPUT_DIR, 'data')
os.makedirs(DATA_DIR, exist_ok=True)

# ============================================================
# STEP 1: LOAD & ENRICH DATA
# ============================================================
print("=" * 65)
print("  INSIGHTIFY — Power BI Dashboard Generator")
print("=" * 65)

df = pd.read_csv('round1_cleaned.csv')
print(f"\n[1/6] Loaded data: {df.shape[0]} rows × {df.shape[1]} columns")

# --- Enrich with analytical columns ---
# Rating categories
def rating_category(r):
    if r >= 4.5: return 'Excellent (4.5+)'
    elif r >= 4.0: return 'Good (4.0–4.4)'
    elif r >= 3.0: return 'Average (3.0–3.9)'
    else: return 'Below Average (<3.0)'

df['rating_category'] = df['rating'].apply(rating_category)

# Cost categories
def cost_category(c):
    if c < 300: return 'Budget (<₹300)'
    elif c < 600: return 'Mid-Range (₹300–600)'
    elif c < 1000: return 'Premium (₹600–1000)'
    else: return 'Luxury (₹1000+)'

df['cost_category'] = df['cost_for_two'].apply(cost_category)

# Cuisine diversity label
def cuisine_label(n):
    if n == 1: return 'Single Cuisine'
    elif n == 2: return 'Dual Cuisine'
    else: return 'Multi Cuisine (3+)'

df['cuisine_diversity'] = df['cuisine_count'].apply(cuisine_label)

# Votes category (engagement level)
def votes_category(v):
    if v < 100: return 'Low (<100)'
    elif v < 500: return 'Medium (100–500)'
    elif v < 1000: return 'High (500–1K)'
    else: return 'Very High (1K+)'

df['engagement_level'] = df['num_votes'].apply(votes_category)

# Sort keys for ordering in Power BI
rating_order = {'Below Average (<3.0)': 1, 'Average (3.0–3.9)': 2, 'Good (4.0–4.4)': 3, 'Excellent (4.5+)': 4}
cost_order = {'Budget (<₹300)': 1, 'Mid-Range (₹300–600)': 2, 'Premium (₹600–1000)': 3, 'Luxury (₹1000+)': 4}
cuisine_order = {'Single Cuisine': 1, 'Dual Cuisine': 2, 'Multi Cuisine (3+)': 3}
engage_order = {'Low (<100)': 1, 'Medium (100–500)': 2, 'High (500–1K)': 3, 'Very High (1K+)': 4}

df['rating_category_sort'] = df['rating_category'].map(rating_order)
df['cost_category_sort'] = df['cost_category'].map(cost_order)
df['cuisine_diversity_sort'] = df['cuisine_diversity'].map(cuisine_order)
df['engagement_level_sort'] = df['engagement_level'].map(engage_order)

# Restaurant ID for fact table
df.insert(0, 'restaurant_id', range(1, len(df) + 1))

print(f"    Enriched with: rating_category, cost_category, cuisine_diversity, engagement_level")


# ============================================================
# STEP 2: CREATE STAR SCHEMA DATA FILES
# ============================================================
print(f"\n[2/6] Creating star-schema data files...")

# --- Fact Table ---
fact_cols = [
    'restaurant_id', 'restaurant_name', 'rating', 'num_votes', 'cost_for_two',
    'cuisine_count', 'online_order', 'table_booking',
    'location', 'restaurant_type', 'service_type',
    'popular_dish', 'cuisines',
    'high_rated', 'multi_cuisine',
    'rating_category', 'rating_category_sort',
    'cost_category', 'cost_category_sort',
    'cuisine_diversity', 'cuisine_diversity_sort',
    'engagement_level', 'engagement_level_sort'
]
fact_df = df[fact_cols].copy()
fact_df.to_csv(os.path.join(DATA_DIR, 'Fact_Restaurants.csv'), index=False)
print(f"    → Fact_Restaurants.csv  ({fact_df.shape[0]} rows)")

# --- Dimension: Location ---
loc_stats = df.groupby('location').agg(
    restaurant_count=('restaurant_id', 'count'),
    avg_rating=('rating', 'mean'),
    avg_cost=('cost_for_two', 'mean'),
    total_votes=('num_votes', 'sum'),
    high_rated_count=('high_rated', 'sum'),
    online_order_count=('online_order', lambda x: (x == 'Yes').sum())
).round(2).reset_index()
loc_stats['high_rated_pct'] = (loc_stats['high_rated_count'] / loc_stats['restaurant_count'] * 100).round(1)
loc_stats['online_order_pct'] = (loc_stats['online_order_count'] / loc_stats['restaurant_count'] * 100).round(1)
loc_stats.to_csv(os.path.join(DATA_DIR, 'Dim_Location.csv'), index=False)
print(f"    → Dim_Location.csv      ({loc_stats.shape[0]} locations)")

# --- Dimension: Restaurant Type ---
rt_stats = df.groupby('restaurant_type').agg(
    restaurant_count=('restaurant_id', 'count'),
    avg_rating=('rating', 'mean'),
    avg_cost=('cost_for_two', 'mean'),
    total_votes=('num_votes', 'sum')
).round(2).reset_index()
rt_stats.to_csv(os.path.join(DATA_DIR, 'Dim_RestaurantType.csv'), index=False)
print(f"    → Dim_RestaurantType.csv ({rt_stats.shape[0]} types)")

# --- Dimension: Service Type ---
st_stats = df.groupby('service_type').agg(
    restaurant_count=('restaurant_id', 'count'),
    avg_rating=('rating', 'mean'),
    avg_cost=('cost_for_two', 'mean')
).round(2).reset_index()
st_stats.to_csv(os.path.join(DATA_DIR, 'Dim_ServiceType.csv'), index=False)
print(f"    → Dim_ServiceType.csv    ({st_stats.shape[0]} types)")

# --- Summary: Cross-tab (Location × Service Type) ---
cross = pd.crosstab(df['location'], df['service_type']).reset_index()
cross.to_csv(os.path.join(DATA_DIR, 'Summary_Location_ServiceType.csv'), index=False)
print(f"    → Summary_Location_ServiceType.csv")

# --- Summary: Top Chains ---
top_chains = df['restaurant_name'].value_counts().head(10)
chain_names = top_chains.index.tolist()
chain_df = df[df['restaurant_name'].isin(chain_names)]
chain_stats = chain_df.groupby('restaurant_name').agg(
    branch_count=('restaurant_id', 'count'),
    avg_rating=('rating', 'mean'),
    rating_std=('rating', 'std'),
    min_rating=('rating', 'min'),
    max_rating=('rating', 'max'),
    avg_cost=('cost_for_two', 'mean'),
    total_votes=('num_votes', 'sum')
).round(2).reset_index()
chain_stats = chain_stats.sort_values('branch_count', ascending=False)
chain_stats.to_csv(os.path.join(DATA_DIR, 'Summary_TopChains.csv'), index=False)
print(f"    → Summary_TopChains.csv  ({chain_stats.shape[0]} chains)")


# ============================================================
# STEP 3: GENERATE DAX MEASURES
# ============================================================
print(f"\n[3/6] Generating DAX measures...")

dax_measures = '''// ================================================================
// INSIGHTIFY — Power BI DAX Measures
// ================================================================
// Import these measures into the Fact_Restaurants table in Power BI.
// Go to: Table Tools → New Measure → paste each measure.
// ================================================================


// ─── KPI MEASURES ───────────────────────────────────────────────

Total Restaurants = 
    COUNTROWS('Fact_Restaurants')

Average Rating = 
    AVERAGE('Fact_Restaurants'[rating])

Average Cost for Two = 
    AVERAGE('Fact_Restaurants'[cost_for_two])

Total Votes = 
    SUM('Fact_Restaurants'[num_votes])

Average Votes = 
    AVERAGE('Fact_Restaurants'[num_votes])

Online Order % = 
    DIVIDE(
        CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[online_order] = "Yes"),
        COUNTROWS('Fact_Restaurants'),
        0
    ) * 100

Table Booking % = 
    DIVIDE(
        CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[table_booking] = "Yes"),
        COUNTROWS('Fact_Restaurants'),
        0
    ) * 100

High Rated % = 
    DIVIDE(
        CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[high_rated] = TRUE()),
        COUNTROWS('Fact_Restaurants'),
        0
    ) * 100

Multi Cuisine % = 
    DIVIDE(
        CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[multi_cuisine] = TRUE()),
        COUNTROWS('Fact_Restaurants'),
        0
    ) * 100


// ─── MARKET & PRICING MEASURES ─────────────────────────────────

Median Cost = 
    MEDIAN('Fact_Restaurants'[cost_for_two])

Min Cost = 
    MIN('Fact_Restaurants'[cost_for_two])

Max Cost = 
    MAX('Fact_Restaurants'[cost_for_two])

Cost Std Dev = 
    STDEV.P('Fact_Restaurants'[cost_for_two])

Online Avg Cost = 
    CALCULATE(
        AVERAGE('Fact_Restaurants'[cost_for_two]),
        'Fact_Restaurants'[online_order] = "Yes"
    )

Non-Online Avg Cost = 
    CALCULATE(
        AVERAGE('Fact_Restaurants'[cost_for_two]),
        'Fact_Restaurants'[online_order] = "No"
    )

Cost Premium (Online vs Non-Online) = 
    [Online Avg Cost] - [Non-Online Avg Cost]


// ─── POPULARITY MEASURES ───────────────────────────────────────

Median Rating = 
    MEDIAN('Fact_Restaurants'[rating])

Rating Std Dev = 
    STDEV.P('Fact_Restaurants'[rating])

Min Rating = 
    MIN('Fact_Restaurants'[rating])

Max Rating = 
    MAX('Fact_Restaurants'[rating])

Rating Range = 
    [Max Rating] - [Min Rating]

High Rated Count = 
    CALCULATE(
        COUNTROWS('Fact_Restaurants'),
        'Fact_Restaurants'[high_rated] = TRUE()
    )

Votes per Restaurant = 
    DIVIDE([Total Votes], [Total Restaurants], 0)


// ─── GEOGRAPHICAL MEASURES ─────────────────────────────────────

Unique Locations = 
    DISTINCTCOUNT('Fact_Restaurants'[location])

Unique Restaurant Types = 
    DISTINCTCOUNT('Fact_Restaurants'[restaurant_type])

Unique Service Types = 
    DISTINCTCOUNT('Fact_Restaurants'[service_type])

Location High Rated % = 
    DIVIDE(
        CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[high_rated] = TRUE()),
        COUNTROWS('Fact_Restaurants'),
        0
    ) * 100


// ─── OPERATIONAL MEASURES ──────────────────────────────────────

Booking Avg Votes = 
    CALCULATE(
        AVERAGE('Fact_Restaurants'[num_votes]),
        'Fact_Restaurants'[table_booking] = "Yes"
    )

Non-Booking Avg Votes = 
    CALCULATE(
        AVERAGE('Fact_Restaurants'[num_votes]),
        'Fact_Restaurants'[online_order] = "No"
    )

Booking Engagement Lift = 
    DIVIDE([Booking Avg Votes], [Non-Booking Avg Votes], 0) - 1


// ─── CONDITIONAL FORMATTING MEASURES ───────────────────────────

Rating Color = 
    SWITCH(
        TRUE(),
        [Average Rating] >= 4.5, "#2EC4B6",
        [Average Rating] >= 4.0, "#4ECDC4",
        [Average Rating] >= 3.0, "#F4A261",
        "#E76F51"
    )

Rating Star Display = 
    VAR _rating = [Average Rating]
    RETURN
        REPT("★", ROUND(_rating, 0)) & REPT("☆", 5 - ROUND(_rating, 0))


// ─── DYNAMIC TITLE MEASURES ────────────────────────────────────

Dashboard Title = 
    VAR _loc = IF(ISFILTERED('Fact_Restaurants'[location]), 
        SELECTEDVALUE('Fact_Restaurants'[location], "Multiple Locations"),
        "All Locations")
    VAR _type = IF(ISFILTERED('Fact_Restaurants'[restaurant_type]),
        SELECTEDVALUE('Fact_Restaurants'[restaurant_type], "Multiple Types"),
        "All Types")
    RETURN
        "Insightify Analytics  |  " & _loc & "  |  " & _type

Active Filters Description = 
    VAR _loc = IF(ISFILTERED('Fact_Restaurants'[location]),
        "Location: " & SELECTEDVALUE('Fact_Restaurants'[location], CONCATENATEX(VALUES('Fact_Restaurants'[location]), 'Fact_Restaurants'[location], ", ")),
        "All Locations")
    VAR _online = IF(ISFILTERED('Fact_Restaurants'[online_order]),
        " | Online: " & SELECTEDVALUE('Fact_Restaurants'[online_order]),
        "")
    VAR _booking = IF(ISFILTERED('Fact_Restaurants'[table_booking]),
        " | Booking: " & SELECTEDVALUE('Fact_Restaurants'[table_booking]),
        "")
    RETURN
        _loc & _online & _booking
'''

dax_path = os.path.join(OUTPUT_DIR, 'DAX_Measures.dax')
with open(dax_path, 'w', encoding='utf-8') as f:
    f.write(dax_measures)
print(f"    → DAX_Measures.dax (30+ measures)")


# ============================================================
# STEP 4: GENERATE POWER QUERY M CODE
# ============================================================
print(f"\n[4/6] Generating Power Query M code...")

m_code = '''// ================================================================
// INSIGHTIFY — Power Query M Code for Power BI
// ================================================================
// Use: Home → Transform Data → Advanced Editor → paste each query
// ================================================================


// ─── QUERY 1: Fact_Restaurants ─────────────────────────────────
// In Power BI: Get Data → Text/CSV → select Fact_Restaurants.csv

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\\data\\Fact_Restaurants.csv"),
        [Delimiter=",", Columns=23, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_id", Int64.Type},
        {"restaurant_name", type text},
        {"rating", type number},
        {"num_votes", Int64.Type},
        {"cost_for_two", type number},
        {"cuisine_count", Int64.Type},
        {"online_order", type text},
        {"table_booking", type text},
        {"location", type text},
        {"restaurant_type", type text},
        {"service_type", type text},
        {"popular_dish", type text},
        {"cuisines", type text},
        {"high_rated", type logical},
        {"multi_cuisine", type logical},
        {"rating_category", type text},
        {"rating_category_sort", Int64.Type},
        {"cost_category", type text},
        {"cost_category_sort", Int64.Type},
        {"cuisine_diversity", type text},
        {"cuisine_diversity_sort", Int64.Type},
        {"engagement_level", type text},
        {"engagement_level_sort", Int64.Type}
    })
in
    Types


// ─── QUERY 2: Dim_Location ────────────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\\data\\Dim_Location.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"location", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type},
        {"high_rated_count", Int64.Type},
        {"online_order_count", Int64.Type},
        {"high_rated_pct", type number},
        {"online_order_pct", type number}
    })
in
    Types


// ─── QUERY 3: Dim_RestaurantType ──────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\\data\\Dim_RestaurantType.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_type", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type}
    })
in
    Types


// ─── QUERY 4: Dim_ServiceType ─────────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\\data\\Dim_ServiceType.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"service_type", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number}
    })
in
    Types


// ─── QUERY 5: Summary_TopChains ───────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\\data\\Summary_TopChains.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_name", type text},
        {"branch_count", Int64.Type},
        {"avg_rating", type number},
        {"rating_std", type number},
        {"min_rating", type number},
        {"max_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type}
    })
in
    Types


// ─── PARAMETER: DataFilePath ──────────────────────────────────
// Create this parameter in Power Query:
// Home → Manage Parameters → New Parameter
//   Name: DataFilePath
//   Type: Text
//   Current Value: <full path to the powerbi folder>
//   e.g.: C:\\Users\\LENOVO\\Downloads\\699d89d586cc0_Insightify_R1\\powerbi

'''

m_path = os.path.join(OUTPUT_DIR, 'PowerQuery_M_Code.m')
with open(m_path, 'w', encoding='utf-8') as f:
    f.write(m_code)
print(f"    → PowerQuery_M_Code.m")


# ============================================================
# STEP 5: GENERATE PBIT TEMPLATE
# ============================================================
print(f"\n[5/6] Generating Power BI Template (.pbit)...")

def make_guid():
    return str(uuid.uuid4())

# --- Build the Tabular Object Model (TOM) schema ---
data_model = {
    "name": "Insightify_Model",
    "compatibilityLevel": 1567,
    "model": {
        "culture": "en-US",
        "dataAccessOptions": {
            "legacyRedirects": True,
            "returnErrorValuesAsNull": True
        },
        "defaultPowerBIDataSourceVersion": "powerBI_V3",
        "sourceQueryCulture": "en-US",
        "tables": [],
        "relationships": [],
        "expressions": [],
        "annotations": [
            {
                "name": "PBI_QueryOrder",
                "value": "[\"Fact_Restaurants\",\"Dim_Location\",\"Dim_RestaurantType\",\"Dim_ServiceType\",\"Summary_TopChains\"]"
            },
            {
                "name": "PBIDesktopVersion",
                "value": "2.126.927.0 (24.02)"
            }
        ]
    }
}

# Helper: Column definitions
def col_def(name, dtype, source_col=None, summarize="none", fmt=None, hidden=False, sort_by=None):
    c = {
        "name": name,
        "dataType": dtype,
        "sourceColumn": source_col or name,
        "summarizeBy": summarize
    }
    if fmt:
        c["formatString"] = fmt
    if hidden:
        c["isHidden"] = True
    if sort_by:
        c["sortByColumn"] = sort_by
    return c

# Helper: Measure definitions
def measure_def(name, expr, fmt=None, desc=None, folder=None):
    m = {
        "name": name,
        "expression": expr
    }
    if fmt:
        m["formatString"] = fmt
    if desc:
        m["description"] = desc
    if folder:
        m["displayFolder"] = folder
    return m


# ─── FACT TABLE ─────────────────────────────────────────────────
csv_path_expr = f"C:\\Users\\LENOVO\\Downloads\\699d89d586cc0_Insightify_R1\\powerbi\\data\\Fact_Restaurants.csv"

fact_m_expr = [
    "let",
    f'    Source = Csv.Document(File.Contents("{csv_path_expr}"),[Delimiter=",", Columns=23, Encoding=65001, QuoteStyle=QuoteStyle.None]),',
    '    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),',
    '    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{',
    '        {"restaurant_id", Int64.Type}, {"restaurant_name", type text},',
    '        {"rating", type number}, {"num_votes", Int64.Type}, {"cost_for_two", type number},',
    '        {"cuisine_count", Int64.Type}, {"online_order", type text}, {"table_booking", type text},',
    '        {"location", type text}, {"restaurant_type", type text}, {"service_type", type text},',
    '        {"popular_dish", type text}, {"cuisines", type text},',
    '        {"high_rated", type logical}, {"multi_cuisine", type logical},',
    '        {"rating_category", type text}, {"rating_category_sort", Int64.Type},',
    '        {"cost_category", type text}, {"cost_category_sort", Int64.Type},',
    '        {"cuisine_diversity", type text}, {"cuisine_diversity_sort", Int64.Type},',
    '        {"engagement_level", type text}, {"engagement_level_sort", Int64.Type}})',
    "in",
    '    #"Changed Type"'
]

fact_table = {
    "name": "Fact_Restaurants",
    "columns": [
        col_def("restaurant_id", "int64", summarize="none"),
        col_def("restaurant_name", "string"),
        col_def("rating", "double", summarize="average", fmt="0.00"),
        col_def("num_votes", "int64", summarize="sum", fmt="#,##0"),
        col_def("cost_for_two", "double", summarize="average", fmt="₹#,##0"),
        col_def("cuisine_count", "int64", summarize="average"),
        col_def("online_order", "string"),
        col_def("table_booking", "string"),
        col_def("location", "string"),
        col_def("restaurant_type", "string"),
        col_def("service_type", "string"),
        col_def("popular_dish", "string"),
        col_def("cuisines", "string"),
        col_def("high_rated", "boolean"),
        col_def("multi_cuisine", "boolean"),
        col_def("rating_category", "string", sort_by="rating_category_sort"),
        col_def("rating_category_sort", "int64", hidden=True),
        col_def("cost_category", "string", sort_by="cost_category_sort"),
        col_def("cost_category_sort", "int64", hidden=True),
        col_def("cuisine_diversity", "string", sort_by="cuisine_diversity_sort"),
        col_def("cuisine_diversity_sort", "int64", hidden=True),
        col_def("engagement_level", "string", sort_by="engagement_level_sort"),
        col_def("engagement_level_sort", "int64", hidden=True),
    ],
    "measures": [
        # KPIs
        measure_def("Total Restaurants", "COUNTROWS('Fact_Restaurants')", "#,##0", "Total number of restaurants", "📊 KPIs"),
        measure_def("Average Rating", "AVERAGE('Fact_Restaurants'[rating])", "0.00", "Mean restaurant rating", "📊 KPIs"),
        measure_def("Average Cost for Two", "AVERAGE('Fact_Restaurants'[cost_for_two])", "₹#,##0", "Mean cost for two people", "📊 KPIs"),
        measure_def("Total Votes", "SUM('Fact_Restaurants'[num_votes])", "#,##0", "Sum of all votes", "📊 KPIs"),
        measure_def("Online Order %", "DIVIDE(CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[online_order] = \"Yes\"), COUNTROWS('Fact_Restaurants'), 0) * 100", "0.0\"%\"", "% restaurants offering online ordering", "📊 KPIs"),
        measure_def("Table Booking %", "DIVIDE(CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[table_booking] = \"Yes\"), COUNTROWS('Fact_Restaurants'), 0) * 100", "0.0\"%\"", "% restaurants offering table booking", "📊 KPIs"),
        measure_def("High Rated %", "DIVIDE(CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[high_rated] = TRUE()), COUNTROWS('Fact_Restaurants'), 0) * 100", "0.0\"%\"", "% of restaurants rated 4.0+", "📊 KPIs"),

        # Market & Pricing
        measure_def("Median Cost", "MEDIAN('Fact_Restaurants'[cost_for_two])", "₹#,##0", folder="💰 Market & Pricing"),
        measure_def("Cost Std Dev", "STDEV.P('Fact_Restaurants'[cost_for_two])", "0.00", folder="💰 Market & Pricing"),
        measure_def("Online Avg Cost", "CALCULATE(AVERAGE('Fact_Restaurants'[cost_for_two]), 'Fact_Restaurants'[online_order] = \"Yes\")", "₹#,##0", folder="💰 Market & Pricing"),
        measure_def("Non-Online Avg Cost", "CALCULATE(AVERAGE('Fact_Restaurants'[cost_for_two]), 'Fact_Restaurants'[online_order] = \"No\")", "₹#,##0", folder="💰 Market & Pricing"),

        # Popularity
        measure_def("Median Rating", "MEDIAN('Fact_Restaurants'[rating])", "0.00", folder="⭐ Popularity"),
        measure_def("Rating Std Dev", "STDEV.P('Fact_Restaurants'[rating])", "0.00", folder="⭐ Popularity"),
        measure_def("High Rated Count", "CALCULATE(COUNTROWS('Fact_Restaurants'), 'Fact_Restaurants'[high_rated] = TRUE())", "#,##0", folder="⭐ Popularity"),
        measure_def("Avg Votes", "AVERAGE('Fact_Restaurants'[num_votes])", "#,##0", folder="⭐ Popularity"),

        # Operational
        measure_def("Booking Avg Votes", "CALCULATE(AVERAGE('Fact_Restaurants'[num_votes]), 'Fact_Restaurants'[table_booking] = \"Yes\")", "#,##0", folder="⚙️ Operational"),
        measure_def("Non-Booking Avg Votes", "CALCULATE(AVERAGE('Fact_Restaurants'[num_votes]), 'Fact_Restaurants'[table_booking] = \"No\")", "#,##0", folder="⚙️ Operational"),

        # Dynamic titles
        measure_def("Dashboard Title",
            "VAR _loc = IF(ISFILTERED('Fact_Restaurants'[location]), SELECTEDVALUE('Fact_Restaurants'[location], \"Multiple Locations\"), \"All Locations\")\n"
            "VAR _type = IF(ISFILTERED('Fact_Restaurants'[restaurant_type]), SELECTEDVALUE('Fact_Restaurants'[restaurant_type], \"Multiple Types\"), \"All Types\")\n"
            "RETURN \"Insightify Analytics  |  \" & _loc & \"  |  \" & _type",
            folder="🏷️ Dynamic"),
        measure_def("Rating Color",
            "SWITCH(TRUE(), [Average Rating] >= 4.5, \"#2EC4B6\", [Average Rating] >= 4.0, \"#4ECDC4\", [Average Rating] >= 3.0, \"#F4A261\", \"#E76F51\")",
            folder="🏷️ Dynamic"),
    ],
    "partitions": [
        {
            "name": "Fact_Restaurants",
            "mode": "import",
            "source": {
                "type": "m",
                "expression": fact_m_expr
            }
        }
    ],
    "annotations": [
        {"name": "PBI_NavigationStepName", "value": "Navigation"},
        {"name": "PBI_ResultType", "value": "Table"}
    ]
}
data_model["model"]["tables"].append(fact_table)


# ─── DIMENSION TABLES ───────────────────────────────────────────
dim_tables_config = [
    {
        "name": "Dim_Location",
        "file": "Dim_Location.csv",
        "columns": [
            col_def("location", "string"),
            col_def("restaurant_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("avg_rating", "double", summarize="average", fmt="0.00"),
            col_def("avg_cost", "double", summarize="average", fmt="₹#,##0"),
            col_def("total_votes", "int64", summarize="sum", fmt="#,##0"),
            col_def("high_rated_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("online_order_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("high_rated_pct", "double", summarize="average", fmt="0.0\"%\""),
            col_def("online_order_pct", "double", summarize="average", fmt="0.0\"%\""),
        ],
        "col_count": 9
    },
    {
        "name": "Dim_RestaurantType",
        "file": "Dim_RestaurantType.csv",
        "columns": [
            col_def("restaurant_type", "string"),
            col_def("restaurant_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("avg_rating", "double", summarize="average", fmt="0.00"),
            col_def("avg_cost", "double", summarize="average", fmt="₹#,##0"),
            col_def("total_votes", "int64", summarize="sum", fmt="#,##0"),
        ],
        "col_count": 5
    },
    {
        "name": "Dim_ServiceType",
        "file": "Dim_ServiceType.csv",
        "columns": [
            col_def("service_type", "string"),
            col_def("restaurant_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("avg_rating", "double", summarize="average", fmt="0.00"),
            col_def("avg_cost", "double", summarize="average", fmt="₹#,##0"),
        ],
        "col_count": 4
    },
    {
        "name": "Summary_TopChains",
        "file": "Summary_TopChains.csv",
        "columns": [
            col_def("restaurant_name", "string"),
            col_def("branch_count", "int64", summarize="sum", fmt="#,##0"),
            col_def("avg_rating", "double", summarize="average", fmt="0.00"),
            col_def("rating_std", "double", summarize="average", fmt="0.00"),
            col_def("min_rating", "double", summarize="min", fmt="0.00"),
            col_def("max_rating", "double", summarize="max", fmt="0.00"),
            col_def("avg_cost", "double", summarize="average", fmt="₹#,##0"),
            col_def("total_votes", "int64", summarize="sum", fmt="#,##0"),
        ],
        "col_count": 8
    }
]

for dim in dim_tables_config:
    dim_csv = os.path.join(OUTPUT_DIR, 'data', dim['file']).replace('\\', '\\\\')
    dim_m = [
        "let",
        f'    Source = Csv.Document(File.Contents("{dim_csv}"),[Delimiter=",", Columns={dim["col_count"]}, Encoding=65001, QuoteStyle=QuoteStyle.None]),',
        '    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])',
        "in",
        '    #"Promoted Headers"'
    ]
    dim_table = {
        "name": dim['name'],
        "columns": dim['columns'],
        "partitions": [
            {
                "name": dim['name'],
                "mode": "import",
                "source": {
                    "type": "m",
                    "expression": dim_m
                }
            }
        ],
        "annotations": [
            {"name": "PBI_ResultType", "value": "Table"}
        ]
    }
    data_model["model"]["tables"].append(dim_table)


# ─── RELATIONSHIPS ──────────────────────────────────────────────
relationships = [
    {
        "name": make_guid(),
        "fromTable": "Fact_Restaurants",
        "fromColumn": "location",
        "toTable": "Dim_Location",
        "toColumn": "location",
        "crossFilteringBehavior": "bothDirections"
    },
    {
        "name": make_guid(),
        "fromTable": "Fact_Restaurants",
        "fromColumn": "restaurant_type",
        "toTable": "Dim_RestaurantType",
        "toColumn": "restaurant_type",
        "crossFilteringBehavior": "bothDirections"
    },
    {
        "name": make_guid(),
        "fromTable": "Fact_Restaurants",
        "fromColumn": "service_type",
        "toTable": "Dim_ServiceType",
        "toColumn": "service_type",
        "crossFilteringBehavior": "bothDirections"
    }
]
data_model["model"]["relationships"] = relationships


# ─── REPORT LAYOUT ──────────────────────────────────────────────
REPORT_WIDTH = 1280
REPORT_HEIGHT = 720

def make_visual_container(visual_type, x, y, w, h, config_extra=None):
    """Create a basic visual container definition"""
    vid = make_guid()
    config = {
        "name": vid,
        "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": 0, "width": w, "height": h}}],
        "singleVisual": {"visualType": visual_type}
    }
    if config_extra:
        config["singleVisual"].update(config_extra)
    return {
        "x": x, "y": y, "z": 0, "width": w, "height": h,
        "config": json.dumps(config),
        "filters": "[]",
        "tabOrder": 0
    }

def make_textbox(x, y, w, h, text, font_size=14, bold=True, color="#1A1A2E"):
    """Create a textbox visual container"""
    vid = make_guid()
    paragraphs = [{
        "textRuns": [{
            "value": text,
            "textStyle": {
                "fontFamily": "Segoe UI Semibold" if bold else "Segoe UI",
                "fontSize": f"{font_size}pt",
                "color": color
            }
        }],
        "horizontalTextAlignment": "left"
    }]
    config = {
        "name": vid,
        "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": 0, "width": w, "height": h}}],
        "singleVisual": {
            "visualType": "textbox",
            "objects": {
                "general": [{
                    "properties": {
                        "paragraphs": paragraphs
                    }
                }]
            }
        }
    }
    return {
        "x": x, "y": y, "z": 0, "width": w, "height": h,
        "config": json.dumps(config),
        "filters": "[]",
        "tabOrder": 0
    }

def make_shape(x, y, w, h, fill_color="#1B6B93"):
    """Create a colored rectangle shape"""
    vid = make_guid()
    config = {
        "name": vid,
        "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": -1, "width": w, "height": h}}],
        "singleVisual": {
            "visualType": "shape",
            "objects": {
                "general": [{"properties": {"keepLayerOrder": True}}],
                "fill": [{"properties": {"fillColor": {"solid": {"color": fill_color}}}}],
                "line": [{"properties": {"show": False}}],
                "rotation": [{"properties": {"angle": 0}}]
            }
        }
    }
    return {
        "x": x, "y": y, "z": -1, "width": w, "height": h,
        "config": json.dumps(config),
        "filters": "[]",
        "tabOrder": 0
    }


def build_report_pages():
    """Build the 5-page report layout"""
    pages = []

    # ─── PAGE 1: EXECUTIVE OVERVIEW ─────────────────────────────
    p1_visuals = []
    # Header bar
    p1_visuals.append(make_shape(0, 0, REPORT_WIDTH, 60, "#1B6B93"))
    p1_visuals.append(make_textbox(20, 8, 600, 44, "INSIGHTIFY — Restaurant Analytics Dashboard", 20, True, "#FFFFFF"))
    p1_visuals.append(make_textbox(660, 15, 600, 30, "Bangalore  |  844 Restaurants  |  8 Locations", 12, False, "#FFFFFF"))

    # KPI Cards row (6 cards)
    kpi_w, kpi_h, kpi_y = 185, 90, 75
    kpi_gap = 15
    for i in range(6):
        p1_visuals.append(make_visual_container("card", 20 + i * (kpi_w + kpi_gap), kpi_y, kpi_w, kpi_h))

    # Slicers row
    slicer_y = kpi_y + kpi_h + 15
    for i in range(3):
        p1_visuals.append(make_visual_container("slicer", 20 + i * 260, slicer_y, 245, 50))

    # Chart area
    chart_y = slicer_y + 65
    p1_visuals.append(make_visual_container("clusteredBarChart", 20, chart_y, 620, 340))
    p1_visuals.append(make_visual_container("donutChart", 660, chart_y, 300, 170))
    p1_visuals.append(make_visual_container("treemap", 660, chart_y + 180, 300, 160))

    # Subtitle
    p1_visuals.append(make_textbox(20, slicer_y + 60, 400, 25, "Top Restaurants by Votes", 12, True))
    p1_visuals.append(make_textbox(660, chart_y - 5, 300, 25, "Online Order Split", 11, True))
    p1_visuals.append(make_textbox(660, chart_y + 175, 300, 25, "By Location", 11, True))

    pages.append({
        "name": "ReportSection_Overview",
        "displayName": "Executive Overview",
        "ordinal": 0,
        "visualContainers": p1_visuals,
        "filters": "[]",
        "config": json.dumps({"visibility": 0, "displayOption": 1}),
        "displayOption": 1,
        "width": REPORT_WIDTH,
        "height": REPORT_HEIGHT
    })

    # ─── PAGE 2: MARKET & PRICING ──────────────────────────────
    p2_visuals = []
    p2_visuals.append(make_shape(0, 0, REPORT_WIDTH, 50, "#264653"))
    p2_visuals.append(make_textbox(20, 8, 800, 34, "Market & Pricing Dynamics", 18, True, "#FFFFFF"))

    # Scatter plot: Cost vs Rating
    p2_visuals.append(make_textbox(20, 55, 500, 25, "The Pricing Sweet Spot: Cost vs Rating", 12, True, "#264653"))
    p2_visuals.append(make_visual_container("scatterChart", 20, 80, 600, 300))

    # Bar chart: Cost by Location
    p2_visuals.append(make_textbox(640, 55, 400, 25, "Average Cost by Location", 12, True, "#264653"))
    p2_visuals.append(make_visual_container("clusteredBarChart", 640, 80, 620, 300))

    # Bottom row
    p2_visuals.append(make_textbox(20, 390, 500, 25, "Online Order Price Comparison", 12, True, "#264653"))
    p2_visuals.append(make_visual_container("clusteredColumnChart", 20, 415, 580, 280))
    p2_visuals.append(make_textbox(620, 390, 400, 25, "Cost Distribution by Category", 12, True, "#264653"))
    p2_visuals.append(make_visual_container("donutChart", 620, 415, 350, 280))

    # Slicers
    p2_visuals.append(make_visual_container("slicer", 990, 415, 270, 120))
    p2_visuals.append(make_visual_container("slicer", 990, 545, 270, 120))

    pages.append({
        "name": "ReportSection_Pricing",
        "displayName": "Market & Pricing",
        "ordinal": 1,
        "visualContainers": p2_visuals,
        "filters": "[]",
        "config": json.dumps({"visibility": 0, "displayOption": 1}),
        "displayOption": 1,
        "width": REPORT_WIDTH,
        "height": REPORT_HEIGHT
    })

    # ─── PAGE 3: POPULARITY ANALYSIS ───────────────────────────
    p3_visuals = []
    p3_visuals.append(make_shape(0, 0, REPORT_WIDTH, 50, "#E76F51"))
    p3_visuals.append(make_textbox(20, 8, 800, 34, "Popularity & Engagement Analysis", 18, True, "#FFFFFF"))

    # Scatter: Votes vs Rating
    p3_visuals.append(make_textbox(20, 55, 600, 25, "The Hype Factor: Votes vs Rating", 12, True, "#E76F51"))
    p3_visuals.append(make_visual_container("scatterChart", 20, 80, 600, 300))

    # Column: Cuisine Diversity vs Rating
    p3_visuals.append(make_textbox(640, 55, 400, 25, "Cuisine Diversity vs Rating", 12, True, "#E76F51"))
    p3_visuals.append(make_visual_container("clusteredColumnChart", 640, 80, 620, 300))

    # Bottom row
    p3_visuals.append(make_textbox(20, 390, 600, 25, "Rating Distribution", 12, True, "#E76F51"))
    p3_visuals.append(make_visual_container("clusteredColumnChart", 20, 415, 580, 280))
    p3_visuals.append(make_textbox(620, 390, 400, 25, "Engagement Level Breakdown", 12, True, "#E76F51"))
    p3_visuals.append(make_visual_container("donutChart", 620, 415, 640, 280))

    pages.append({
        "name": "ReportSection_Popularity",
        "displayName": "Popularity Analysis",
        "ordinal": 2,
        "visualContainers": p3_visuals,
        "filters": "[]",
        "config": json.dumps({"visibility": 0, "displayOption": 1}),
        "displayOption": 1,
        "width": REPORT_WIDTH,
        "height": REPORT_HEIGHT
    })

    # ─── PAGE 4: GEOGRAPHICAL TRENDS ───────────────────────────
    p4_visuals = []
    p4_visuals.append(make_shape(0, 0, REPORT_WIDTH, 50, "#2EC4B6"))
    p4_visuals.append(make_textbox(20, 8, 800, 34, "Geographical Trends", 18, True, "#FFFFFF"))

    # Bar: Foodie Hubs
    p4_visuals.append(make_textbox(20, 55, 600, 25, "Foodie Hubs: High-Rated Restaurants by Location", 12, True, "#264653"))
    p4_visuals.append(make_visual_container("clusteredBarChart", 20, 80, 760, 300))

    # Pie: Indiranagar Service Types
    p4_visuals.append(make_textbox(800, 55, 400, 25, "Service Types in Indiranagar", 12, True, "#264653"))
    p4_visuals.append(make_visual_container("pieChart", 800, 80, 460, 300))

    # Bottom: Matrix heatmap
    p4_visuals.append(make_textbox(20, 390, 600, 25, "Location × Service Type Breakdown", 12, True, "#264653"))
    p4_visuals.append(make_visual_container("pivotTable", 20, 415, 1240, 280))

    pages.append({
        "name": "ReportSection_Geo",
        "displayName": "Geographical Trends",
        "ordinal": 3,
        "visualContainers": p4_visuals,
        "filters": "[]",
        "config": json.dumps({"visibility": 0, "displayOption": 1}),
        "displayOption": 1,
        "width": REPORT_WIDTH,
        "height": REPORT_HEIGHT
    })

    # ─── PAGE 5: OPERATIONAL INSIGHTS ──────────────────────────
    p5_visuals = []
    p5_visuals.append(make_shape(0, 0, REPORT_WIDTH, 50, "#F4A261"))
    p5_visuals.append(make_textbox(20, 8, 800, 34, "Operational Insights", 18, True, "#FFFFFF"))

    # Table Booking vs Votes
    p5_visuals.append(make_textbox(20, 55, 600, 25, "Impact of Table Booking on Engagement", 12, True, "#264653"))
    p5_visuals.append(make_visual_container("clusteredColumnChart", 20, 80, 580, 280))

    # Chain Rating Consistency
    p5_visuals.append(make_textbox(620, 55, 400, 25, "Top Chain Rating Consistency", 12, True, "#264653"))
    p5_visuals.append(make_visual_container("clusteredBarChart", 620, 80, 640, 280))

    # Bottom
    p5_visuals.append(make_textbox(20, 375, 600, 25, "Rating by Restaurant Type", 12, True, "#264653"))
    p5_visuals.append(make_visual_container("clusteredBarChart", 20, 400, 580, 300))
    p5_visuals.append(make_textbox(620, 375, 400, 25, "Detailed Data Explorer", 12, True, "#264653"))
    p5_visuals.append(make_visual_container("tableEx", 620, 400, 640, 300))

    pages.append({
        "name": "ReportSection_Ops",
        "displayName": "Operational Insights",
        "ordinal": 4,
        "visualContainers": p5_visuals,
        "filters": "[]",
        "config": json.dumps({"visibility": 0, "displayOption": 1}),
        "displayOption": 1,
        "width": REPORT_WIDTH,
        "height": REPORT_HEIGHT
    })

    return pages


# Build report
report_id = make_guid()
pages = build_report_pages()

report_layout = {
    "id": 0,
    "reportId": report_id,
    "sections": pages,
    "config": json.dumps({
        "version": "5.50",
        "themeCollection": {"baseTheme": {"name": "Insightify", "reportVersionAtImport": "5.50"}},
        "activeSectionIndex": 0,
        "defaultDrillFilterOtherVisuals": True,
        "linguisticSchemaSyncVersion": 2,
        "settings": {
            "useStylableVisualContainerHeader": True,
            "exportDataMode": 1,
            "useNewFilterPaneExperience": True,
            "allowChangeFilterTypes": True,
            "useEnhancedTooltips": True,
            "isPersistentUserStateDisabled": True
        },
        "objects": {
            "section": [{
                "properties": {
                    "verticalAlignment": {"expr": {"Literal": {"Value": "'Top'"}}},
                    "background": {"solid": {"color": {"expr": {"ThemeDataColor": {"ColorId": 0, "Percent": -0.5}}}}}
                }
            }]
        }
    }),
    "layoutOptimization": 0
}


# --- Read theme for embedding ---
theme_path = os.path.join(WORK_DIR, 'Insightify_PowerBI_Theme.json')
with open(theme_path, 'r', encoding='utf-8') as f:
    theme_data = json.load(f)


# --- Content Types XML ---
content_types_xml = '''<?xml version="1.0" encoding="utf-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="json" ContentType="application/json"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>'''


# --- Assemble PBIT ---
pbit_path = os.path.join(OUTPUT_DIR, 'Insightify_Dashboard.pbit')
try:
    with zipfile.ZipFile(pbit_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        # Content types
        zf.writestr('[Content_Types].xml', content_types_xml)

        # Version
        zf.writestr('Version', '2.0')

        # Metadata
        zf.writestr('Metadata', json.dumps({"version": "1.0", "type": 2}, indent=2))

        # Settings
        zf.writestr('Settings', json.dumps({"version": "1.0"}, indent=2))

        # Data Model Schema
        zf.writestr('DataModelSchema', json.dumps(data_model, indent=2, ensure_ascii=False))

        # Diagram Layout
        diagram = {
            "version": "1.0",
            "diagrams": [{
                "ordinal": 0,
                "nodes": [
                    {"location": {"x": 300, "y": 200}, "nodeIndex": 0},
                    {"location": {"x": 50, "y": 50}, "nodeIndex": 1},
                    {"location": {"x": 550, "y": 50}, "nodeIndex": 2},
                    {"location": {"x": 300, "y": 450}, "nodeIndex": 3},
                ]
            }]
        }
        zf.writestr('DiagramLayout', json.dumps(diagram, indent=2))

        # Report Layout
        zf.writestr('Report/Layout', json.dumps(report_layout, indent=2, ensure_ascii=False))

        # Embedded theme
        zf.writestr('Report/StaticResources/SharedResources/BaseThemes/CY24SU06.json',
                     json.dumps(theme_data, indent=2, ensure_ascii=False))

    print(f"    → Insightify_Dashboard.pbit (Power BI Template)")
except Exception as e:
    print(f"    ⚠ PBIT generation had an issue: {e}")
    print(f"    → You can still build the dashboard manually using the data files + DAX measures")


# ============================================================
# STEP 6: GENERATE SETUP GUIDE
# ============================================================
print(f"\n[6/6] Generating setup guide...")

# Pre-compute stats for the guide
avg_rating = df['rating'].mean()
avg_cost = df['cost_for_two'].mean()
online_pct = (df['online_order'] == 'Yes').mean() * 100
hi_pct = df['high_rated'].mean() * 100
corr_cost_rating = df['cost_for_two'].corr(df['rating'])
corr_votes_rating = df['num_votes'].corr(df['rating'])

guide = f'''# Insightify — Power BI Dashboard Setup Guide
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
| Total Restaurants | {len(df)} |
| Average Rating | {avg_rating:.2f} |
| Average Cost for Two | ₹{avg_cost:.0f} |
| Online Ordering | {online_pct:.0f}% |
| High Rated (4.0+) | {hi_pct:.0f}% |
| Cost ↔ Rating Correlation | {corr_cost_rating:.3f} (weak) |
| Votes ↔ Rating Correlation | {corr_votes_rating:.3f} (near-zero) |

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
'''

guide_path = os.path.join(OUTPUT_DIR, 'README_PowerBI_Setup.md')
with open(guide_path, 'w', encoding='utf-8') as f:
    f.write(guide)
print(f"    → README_PowerBI_Setup.md")


# ============================================================
# SUMMARY
# ============================================================
print(f"\n{'=' * 65}")
print(f"  ALL DONE! Power BI Dashboard assets generated.")
print(f"{'=' * 65}")
print(f"\n  Output folder: {OUTPUT_DIR}")
print(f"\n  Files created:")
print(f"    📁 powerbi/")
print(f"    ├── 📊 Insightify_Dashboard.pbit     (Power BI Template)")
print(f"    ├── 🎨 DAX_Measures.dax               (30+ DAX measures)")
print(f"    ├── 🔧 PowerQuery_M_Code.m            (M code for data import)")
print(f"    ├── 📖 README_PowerBI_Setup.md         (Step-by-step guide)")
print(f"    └── 📁 data/")
print(f"        ├── Fact_Restaurants.csv           ({len(df)} rows)")
print(f"        ├── Dim_Location.csv               ({loc_stats.shape[0]} locations)")
print(f"        ├── Dim_RestaurantType.csv          ({rt_stats.shape[0]} types)")
print(f"        ├── Dim_ServiceType.csv             ({st_stats.shape[0]} types)")
print(f"        ├── Summary_TopChains.csv           ({chain_stats.shape[0]} chains)")
print(f"        └── Summary_Location_ServiceType.csv")
print(f"\n  Theme file (also at root):")
print(f"    🎨 Insightify_PowerBI_Theme.json")
print(f"\n  NEXT STEPS:")
print(f"    1. Open Insightify_Dashboard.pbit in Power BI Desktop")
print(f"    2. Update data source paths if needed")
print(f"    3. Import the theme (View → Themes → Browse)")
print(f"    4. Drag measures onto the placeholder visuals")
print(f"    5. Refer to README_PowerBI_Setup.md for detailed specs")
print(f"\n{'=' * 65}")
