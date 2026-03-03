"""
Insightify Round 1 - Data Cleaning & Visualization
====================================================
Tasks:
  1. Data Cleaning (redundant cols, rename, dedup, clean cols, drop NaN, transforms)
  2. Visualizations for Market & Pricing, Popularity, Geographical Trends, Operational Insights
"""

import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import os
import warnings
warnings.filterwarnings('ignore')

# Set style
sns.set_theme(style="whitegrid")
plt.rcParams.update({'figure.dpi': 150, 'savefig.dpi': 150, 'font.size': 10})

WORK_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(WORK_DIR)

# ============================================================
# STEP 1: LOAD DATA
# ============================================================
df = pd.read_csv('round1.csv')
print(f"Original shape: {df.shape}")

# ============================================================
# STEP 2: DATA CLEANING
# ============================================================

# --- 2a. Delete redundant columns ---
# 'address' is just a generated label (Address_XXX, Bangalore) — not useful for analysis
# 'phone' is a dummy phone number — not useful
# 'reviews_list' is a constant placeholder "Sample Review Text..." — no real info
# 'listed_in(city)' has only one value "Bengaluru" — no variability
redundant_cols = ['address', 'phone', 'reviews_list', 'listed_in(city)']
df.drop(columns=redundant_cols, inplace=True)
print(f"After dropping redundant columns {redundant_cols}: {df.shape}")

# --- 2b. Rename columns for clarity ---
df.rename(columns={
    'name': 'restaurant_name',
    'online_order': 'online_order',
    'book_table': 'table_booking',
    'rate': 'rating',
    'votes': 'num_votes',
    'location': 'location',
    'rest_type': 'restaurant_type',
    'dish_liked': 'popular_dish',
    'cuisines': 'cuisines',
    'approx_cost(for two people)': 'cost_for_two',
    'cuisines_count': 'cuisine_count',
    'listed_in(type)': 'service_type'
}, inplace=True)
print(f"Columns renamed: {list(df.columns)}")

# --- 2c. Drop duplicates ---
dup_count = df.duplicated().sum()
df.drop_duplicates(inplace=True)
print(f"Dropped {dup_count} duplicate rows. Shape: {df.shape}")

# --- 2d. Clean individual columns ---

# Clean 'rating': remove '/5', handle 'NEW' and '-' as NaN, convert to float
df['rating'] = df['rating'].replace({'NEW': None, '-': None})
df['rating'] = df['rating'].str.replace('/5', '', regex=False)
df['rating'] = pd.to_numeric(df['rating'], errors='coerce')

# Clean 'cost_for_two': remove commas, convert to numeric
df['cost_for_two'] = df['cost_for_two'].str.replace(',', '', regex=False)
df['cost_for_two'] = pd.to_numeric(df['cost_for_two'], errors='coerce')

# Convert online_order and table_booking to boolean-friendly values (keep as categorical)
df['online_order'] = df['online_order'].str.strip()
df['table_booking'] = df['table_booking'].str.strip()

# Strip whitespace from string columns
str_cols = df.select_dtypes(include='object').columns
for col in str_cols:
    df[col] = df[col].str.strip()

print(f"\nNull counts after cleaning columns:")
print(df.isnull().sum())

# --- 2e. Remove NaN values ---
df.dropna(inplace=True)
df.reset_index(drop=True, inplace=True)
print(f"\nAfter dropping NaN rows. Final shape: {df.shape}")

# --- 2f. Additional transformations ---
# Create a 'high_rated' flag (rating >= 4.0)
df['high_rated'] = df['rating'] >= 4.0

# Create a 'multi_cuisine' flag (cuisine_count >= 3)
df['multi_cuisine'] = df['cuisine_count'] >= 3

print(f"\nFinal dtypes:\n{df.dtypes}")
print(f"\nCleaned data sample:\n{df.head()}")

# --- Save cleaned dataset ---
cleaned_path = os.path.join(WORK_DIR, 'round1_cleaned.csv')
df.to_csv(cleaned_path, index=False)
print(f"\nCleaned dataset saved to: {cleaned_path}")

# ============================================================
# STEP 3: VISUALIZATIONS
# ============================================================
output_dir = os.path.join(WORK_DIR, 'visualizations')
os.makedirs(output_dir, exist_ok=True)


# -------------------------------------------------------
# 1. MARKET & PRICING DYNAMICS
# -------------------------------------------------------

# Q1: Does higher cost for two correlate with higher rating?
fig, ax = plt.subplots(figsize=(10, 6))
sns.scatterplot(data=df, x='cost_for_two', y='rating', alpha=0.5, ax=ax, color='steelblue')
# Add a regression line
sns.regplot(data=df, x='cost_for_two', y='rating', scatter=False, ax=ax, color='red', line_kws={'linewidth': 2})
corr = df['cost_for_two'].corr(df['rating'])
ax.set_title(f'Cost for Two vs Rating (Correlation: {corr:.3f})', fontsize=14, fontweight='bold')
ax.set_xlabel('Approximate Cost for Two (₹)')
ax.set_ylabel('Rating')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '1a_cost_vs_rating.png'))
plt.close()
print(f"\n[Viz 1a] Cost vs Rating — Pearson Correlation: {corr:.3f}")

# Q2: Cost distribution by Location — Whitefield vs Koramangala
fig, ax = plt.subplots(figsize=(10, 6))
loc_filter = df[df['location'].isin(['Whitefield', 'Koramangala'])]
sns.boxplot(data=loc_filter, x='location', y='cost_for_two', palette='Set2', ax=ax)
ax.set_title('Cost Distribution: Whitefield vs Koramangala', fontsize=14, fontweight='bold')
ax.set_xlabel('Location')
ax.set_ylabel('Cost for Two (₹)')
# Add mean markers
means = loc_filter.groupby('location')['cost_for_two'].mean()
for i, loc in enumerate(means.index):
    ax.text(i, means[loc] + 30, f'Mean: ₹{means[loc]:.0f}', ha='center', fontweight='bold', color='darkred')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '1b_cost_whitefield_vs_koramangala.png'))
plt.close()
print(f"[Viz 1b] Whitefield avg cost: ₹{means.get('Whitefield', 'N/A'):.0f}, Koramangala avg cost: ₹{means.get('Koramangala', 'N/A'):.0f}")

# Q3: Price difference — Online ordering vs not
fig, ax = plt.subplots(figsize=(8, 6))
sns.boxplot(data=df, x='online_order', y='cost_for_two', palette='pastel', ax=ax)
ax.set_title('Cost for Two: Online Order vs No Online Order', fontsize=14, fontweight='bold')
ax.set_xlabel('Online Order Available')
ax.set_ylabel('Cost for Two (₹)')
means_oo = df.groupby('online_order')['cost_for_two'].mean()
for i, key in enumerate(means_oo.index):
    ax.text(i, means_oo[key] + 30, f'Mean: ₹{means_oo[key]:.0f}', ha='center', fontweight='bold', color='darkred')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '1c_cost_online_order.png'))
plt.close()
print(f"[Viz 1c] Online=Yes avg: ₹{means_oo.get('Yes', 'N/A'):.0f}, Online=No avg: ₹{means_oo.get('No', 'N/A'):.0f}")


# -------------------------------------------------------
# 2. DEEP DIVES INTO POPULARITY
# -------------------------------------------------------

# Q4: Votes vs Rating — "Hype" factor
fig, ax = plt.subplots(figsize=(10, 6))
sns.scatterplot(data=df, x='num_votes', y='rating', alpha=0.5, ax=ax, color='darkorange')
sns.regplot(data=df, x='num_votes', y='rating', scatter=False, ax=ax, color='darkred', line_kws={'linewidth': 2})
corr_votes = df['num_votes'].corr(df['rating'])
ax.set_title(f'Votes vs Rating — "Hype" Factor (Correlation: {corr_votes:.3f})', fontsize=14, fontweight='bold')
ax.set_xlabel('Number of Votes')
ax.set_ylabel('Rating')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '2a_votes_vs_rating.png'))
plt.close()
print(f"\n[Viz 2a] Votes vs Rating — Pearson Correlation: {corr_votes:.3f}")

# Q5: Cuisine diversity vs rating (3+ cuisines vs single-cuisine)
fig, ax = plt.subplots(figsize=(8, 6))
df['cuisine_category'] = df['cuisine_count'].apply(
    lambda x: 'Single Cuisine (1)' if x == 1 else ('2 Cuisines' if x == 2 else '3+ Cuisines')
)
order = ['Single Cuisine (1)', '2 Cuisines', '3+ Cuisines']
sns.boxplot(data=df, x='cuisine_category', y='rating', order=order, palette='viridis', ax=ax)
means_cc = df.groupby('cuisine_category')['rating'].mean()
for i, cat in enumerate(order):
    if cat in means_cc.index:
        ax.text(i, means_cc[cat] + 0.05, f'Avg: {means_cc[cat]:.2f}', ha='center', fontweight='bold', color='darkred')
ax.set_title('Cuisine Diversity vs Rating', fontsize=14, fontweight='bold')
ax.set_xlabel('Cuisine Category')
ax.set_ylabel('Rating')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '2b_cuisine_diversity_vs_rating.png'))
plt.close()
print(f"[Viz 2b] Single cuisine avg: {means_cc.get('Single Cuisine (1)', 'N/A'):.2f}, 3+ cuisines avg: {means_cc.get('3+ Cuisines', 'N/A'):.2f}")


# -------------------------------------------------------
# 3. GEOGRAPHICAL TRENDS
# -------------------------------------------------------

# Q6: Foodie hubs — locations with highest concentration of high-rated (4.0+) restaurants
fig, ax = plt.subplots(figsize=(10, 6))
high_rated_by_loc = df[df['high_rated']].groupby('location').size().sort_values(ascending=False)
total_by_loc = df.groupby('location').size()
high_pct = ((high_rated_by_loc / total_by_loc) * 100).sort_values(ascending=False)

# Bar chart — count of high rated restaurants
colors = sns.color_palette('coolwarm', len(high_rated_by_loc))
bars = ax.bar(high_rated_by_loc.index, high_rated_by_loc.values, color=colors)
ax.set_title('Foodie Hubs: Count of High-Rated (4.0+) Restaurants by Location', fontsize=14, fontweight='bold')
ax.set_xlabel('Location')
ax.set_ylabel('Number of High-Rated Restaurants')
ax.tick_params(axis='x', rotation=45)
# Add percentage labels
for i, (loc, count) in enumerate(high_rated_by_loc.items()):
    pct = high_pct.get(loc, 0)
    ax.text(i, count + 1, f'{pct:.0f}%', ha='center', fontsize=9, fontweight='bold')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '3a_foodie_hubs.png'))
plt.close()
print(f"\n[Viz 3a] Foodie Hubs (count of 4.0+ rated):\n{high_rated_by_loc}")

# Q7: Service type availability in Indiranagar
fig, ax = plt.subplots(figsize=(8, 6))
indiranagar = df[df['location'] == 'Indiranagar']
service_counts = indiranagar['service_type'].value_counts()
colors_pie = sns.color_palette('Set3', len(service_counts))
wedges, texts, autotexts = ax.pie(service_counts.values, labels=service_counts.index, autopct='%1.1f%%',
                                   colors=colors_pie, startangle=140)
ax.set_title('Service Type Distribution in Indiranagar', fontsize=14, fontweight='bold')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '3b_indiranagar_service_types.png'))
plt.close()
print(f"[Viz 3b] Indiranagar service types:\n{service_counts}")


# -------------------------------------------------------
# 4. OPERATIONAL INSIGHTS
# -------------------------------------------------------

# Q8: Table booking impact on votes (engagement)
fig, ax = plt.subplots(figsize=(8, 6))
sns.boxplot(data=df, x='table_booking', y='num_votes', palette='Accent', ax=ax)
means_tb = df.groupby('table_booking')['num_votes'].mean()
for i, key in enumerate(means_tb.index):
    ax.text(i, means_tb[key] + 30, f'Mean: {means_tb[key]:.0f}', ha='center', fontweight='bold', color='darkred')
ax.set_title('Impact of Table Booking on Engagement (Votes)', fontsize=14, fontweight='bold')
ax.set_xlabel('Table Booking Available')
ax.set_ylabel('Number of Votes')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '4a_table_booking_vs_votes.png'))
plt.close()
print(f"\n[Viz 4a] Booking=Yes avg votes: {means_tb.get('Yes', 'N/A'):.0f}, Booking=No avg votes: {means_tb.get('No', 'N/A'):.0f}")

# Q9: Rating consistency across top 5 chains
top_chains = df['restaurant_name'].value_counts().head(5).index.tolist()
chain_df = df[df['restaurant_name'].isin(top_chains)]

fig, ax = plt.subplots(figsize=(12, 6))
sns.boxplot(data=chain_df, x='restaurant_name', y='rating', order=top_chains, palette='muted', ax=ax)
sns.stripplot(data=chain_df, x='restaurant_name', y='rating', order=top_chains,
              color='black', alpha=0.3, size=4, jitter=True, ax=ax)
# Annotate with std dev
chain_stats = chain_df.groupby('restaurant_name')['rating'].agg(['mean', 'std'])
for i, chain in enumerate(top_chains):
    if chain in chain_stats.index:
        m = chain_stats.loc[chain, 'mean']
        s = chain_stats.loc[chain, 'std']
        ax.text(i, m + 0.15, f'μ={m:.2f}\nσ={s:.2f}', ha='center', fontsize=8, fontweight='bold', color='darkblue')
ax.set_title('Rating Consistency Across Top 5 Restaurant Chains', fontsize=14, fontweight='bold')
ax.set_xlabel('Restaurant Chain')
ax.set_ylabel('Rating')
plt.tight_layout()
fig.savefig(os.path.join(output_dir, '4b_chain_rating_consistency.png'))
plt.close()
print(f"[Viz 4b] Rating stats for top chains:\n{chain_stats.loc[top_chains]}")

# Drop helper column
df.drop(columns=['cuisine_category'], inplace=True)

print("\n" + "="*60)
print("ALL DONE! Outputs saved:")
print(f"  - Cleaned CSV: {cleaned_path}")
print(f"  - Visualizations: {output_dir}/")
print("="*60)
