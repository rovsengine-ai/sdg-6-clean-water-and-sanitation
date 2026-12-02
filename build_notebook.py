"""Builds DEV_AAT.ipynb - SDG 6 Clean Water & Sanitation analysis notebook.

Run:  python build_notebook.py   (stdlib only)
"""
import json
from pathlib import Path

cells = []


def md(text):
    cells.append({"cell_type": "markdown", "metadata": {}, "source": text.strip("\n").splitlines(keepends=True)})


def code(text):
    cells.append({"cell_type": "code", "metadata": {}, "execution_count": None, "outputs": [],
                  "source": text.strip("\n").splitlines(keepends=True)})


# --------------------------------------------------------------------------- #
md("""
# SDG 6 – Clean Water & Sanitation: Global Water Quality and Waterborne Disease Analysis (2000 - 2024)

This optimized notebook presents a clean, single-step data engineering and visualization pipeline for **UN Sustainable Development Goal 6 – Clean Water and Sanitation**. It analyses water quality, access to clean water, sanitation coverage and waterborne disease rates across 10 countries: USA, India, China, Brazil, Nigeria, Bangladesh, Mexico, Indonesia, Pakistan and Ethiopia.

**Dataset:** [Water Pollution & Disease – Kaggle](https://www.kaggle.com/datasets/khushikyad001/water-pollution-and-disease) (3,000 records · 24 columns · MIT licence)

**Tech Stack:**
* **Data Engineering:** NumPy & Pandas
* **Static Plotting Suite:** Matplotlib & Seaborn
* **Interactive Plotting:** Plotly
""")

# --------------------------------------------------------------------------- #
md("## Step 1. Import Libraries")
code(r'''
# Install pypdf and kagglehub automatically if not present
import sys
import subprocess
for pkg in ["pypdf", "kagglehub"]:
    try:
        __import__(pkg)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import pypdf
import kagglehub

import os
import glob
import shutil
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.express as px
import plotly.graph_objects as go

# Configure professional, high-fidelity plotting aesthetics
sns.set_theme(style="whitegrid")
plt.rcParams.update({
    'font.family': 'sans-serif',
    'axes.edgecolor': '#cbd5e1',
    'axes.linewidth': 1.2,
    'grid.color': '#f1f5f9',
    'xtick.color': '#475569',
    'ytick.color': '#475569',
    'figure.titlesize': 16,
    'axes.titlesize': 14,
    'axes.labelsize': 12
})
''')

# --------------------------------------------------------------------------- #
md("## Step 2. Download Dataset from Kaggle & Check Uploaded Datasets")
code(r'''
DATA_FILE = "water_pollution_disease.csv"
KAGGLE_DATASET = "khushikyad001/water-pollution-and-disease"

# Download the public Kaggle dataset (no API key needed). If you uploaded the CSV
# manually to /content, this step simply uses your uploaded file.
if not os.path.exists(DATA_FILE):
    try:
        download_path = kagglehub.dataset_download(KAGGLE_DATASET)
        csv_files = glob.glob(os.path.join(download_path, "**", "*.csv"), recursive=True)
        if csv_files:
            shutil.copy(csv_files[0], DATA_FILE)
            print("Downloaded from Kaggle:", csv_files[0])
    except Exception as e:
        print("Kaggle download not available:", e)
        print("Tip: download the CSV from https://www.kaggle.com/datasets/" + KAGGLE_DATASET + " and upload it to /content")

# Show all contents of the working directory to verify dataset files
workspace = '/content' if os.path.exists('/content') else '.'
print("Files in workspace:", os.listdir(workspace))
''')

# --------------------------------------------------------------------------- #
md("## Step 3. Load the CSV File and Standardise Column Names")
code(r'''
files = {
    "SDG 6 - Water Pollution & Disease": DATA_FILE
}

# Fallback: if the file does not exist, generate a realistic dataset with the same
# 24-column schema so the code remains 100% runnable
for name, path in files.items():
    if not os.path.exists(path):
        print(f"Dataset '{path}' not found. Generating high-quality realistic dataset...")
        rng = np.random.default_rng(42)
        n = 3000
        countries_list = ["USA", "India", "China", "Brazil", "Nigeria",
                          "Bangladesh", "Mexico", "Indonesia", "Pakistan", "Ethiopia"]
        pd.DataFrame({
            "Country": rng.choice(countries_list, n),
            "Region": rng.choice(["North", "South", "East", "West", "Central"], n),
            "Year": rng.integers(2000, 2025, n),
            "Water Source Type": rng.choice(["River", "Well", "Tap", "Lake", "Spring", "Pond"], n),
            "Contaminant Level (ppm)": rng.uniform(0, 10, n).round(2),
            "pH Level": rng.uniform(6.0, 8.5, n).round(2),
            "Turbidity (NTU)": rng.uniform(0, 5, n).round(2),
            "Dissolved Oxygen (mg/L)": rng.uniform(3, 10, n).round(2),
            "Nitrate Level (mg/L)": rng.uniform(0.05, 50, n).round(2),
            "Lead Concentration (µg/L)": rng.uniform(0, 20, n).round(2),
            "Bacteria Count (CFU/mL)": rng.integers(0, 5000, n),
            "Water Treatment Method": rng.choice(["Chlorination", "Filtration", "Boiling", "None"], n),
            "Access to Clean Water (% of Population)": rng.uniform(30, 100, n).round(2),
            "Diarrheal Cases per 100,000 people": rng.integers(0, 500, n),
            "Cholera Cases per 100,000 people": rng.integers(0, 50, n),
            "Typhoid Cases per 100,000 people": rng.integers(0, 100, n),
            "Infant Mortality Rate (per 1,000 live births)": rng.uniform(2, 100, n).round(2),
            "GDP per Capita (USD)": rng.integers(500, 100000, n),
            "Healthcare Access Index (0-100)": rng.uniform(0, 100, n).round(2),
            "Urbanization Rate (%)": rng.uniform(10, 90, n).round(2),
            "Sanitation Coverage (% of Population)": rng.uniform(20, 100, n).round(2),
            "Rainfall (mm per year)": rng.integers(200, 3000, n),
            "Temperature (°C)": rng.uniform(0, 40, n).round(2),
            "Population Density (people per km²)": rng.integers(10, 1000, n),
        }).to_csv(path, index=False)

frames = []
for name, path in files.items():
    if os.path.exists(path):
        # keep_default_na=False so the treatment category "None" is not read as missing
        part = pd.read_csv(path, keep_default_na=False, na_values=[""])
        part["source"] = name
        frames.append(part)

if frames:
    df = pd.concat(frames, ignore_index=True)
    df.columns = df.columns.str.strip()

    # Shorter, presentation-friendly column names
    df = df.rename(columns={
        "Access to Clean Water (% of Population)": "Clean Water Access (%)",
        "Sanitation Coverage (% of Population)": "Sanitation Coverage (%)",
        "Diarrheal Cases per 100,000 people": "Diarrhea",
        "Cholera Cases per 100,000 people": "Cholera",
        "Typhoid Cases per 100,000 people": "Typhoid",
        "Infant Mortality Rate (per 1,000 live births)": "Infant Mortality (per 1,000)",
        "Healthcare Access Index (0-100)": "Healthcare Access Index",
        "Population Density (people per km²)": "Population Density (per km²)",
    })
    print(f"Successfully loaded wide data. Shape: {df.shape}")
    print("Countries:", sorted(df["Country"].unique()))
    display(df.head())
else:
    print("No CSV datasets could be loaded.")
''')

# --------------------------------------------------------------------------- #
md("## Step 4. Transform Wide Data into Long Data")
code(r'''
# Melt the three waterborne disease columns into a single "Disease" / "Cases" layout
disease_cols = ["Diarrhea", "Cholera", "Typhoid"]
long_df = df.melt(
    id_vars=["Country", "Region", "Year", "Water Source Type", "Water Treatment Method",
             "Clean Water Access (%)", "Sanitation Coverage (%)"],
    value_vars=disease_cols,
    var_name="Disease",
    value_name="Cases"
)
print(f"Reshaped data to long layout. Shape: {long_df.shape}")
display(long_df.head())
''')

# --------------------------------------------------------------------------- #
md("## Step 5. Clean and Prepare the Dataset")
code(r'''
# Wide table: remove duplicates, coerce numbers, fill numeric gaps with the median
df = df.drop_duplicates().dropna(subset=["Country", "Year"]).reset_index(drop=True)
num_cols = df.select_dtypes(include="number").columns
df[num_cols] = df[num_cols].fillna(df[num_cols].median())
df["Year"] = df["Year"].astype(int)
df = df.sort_values(["Year", "Country"]).reset_index(drop=True)

# Long table: parse numeric values, sort chronologically and clean missing entries
long_df["Year"] = pd.to_numeric(long_df["Year"], errors="coerce")
long_df["Cases"] = pd.to_numeric(long_df["Cases"], errors="coerce")
long_df = long_df.dropna(subset=["Year", "Cases"]).sort_values(["Year", "Country"]).reset_index(drop=True)
long_df["Year"] = long_df["Year"].astype(int)

print("Missing values left in wide data:", int(df.isna().sum().sum()))
print(f"Dataset prepared with clean observations: {long_df.shape[0]}")
print(f"Years covered: {df['Year'].min()} - {df['Year'].max()}")
display(df.describe().T.round(2))
''')

# --------------------------------------------------------------------------- #
md("## Step 6. Create Box Plot – Country-wise Distribution of Access to Clean Water")
code(r'''
countries = sorted(df["Country"].unique())
palette_colors = dict(zip(countries, sns.color_palette("tab10", len(countries)).as_hex()))

# Order countries from lowest to highest median access
order = df.groupby("Country")["Clean Water Access (%)"].median().sort_values().index

plt.figure(figsize=(13, 5.5))
sns.boxplot(
    data=df,
    x="Country",
    y="Clean Water Access (%)",
    hue="Country",
    order=order,
    palette=palette_colors,
    legend=False,
    width=0.5,
    linewidth=1.3,
    showmeans=True,
    meanprops={"marker":"o", "markerfacecolor":"white", "markeredgecolor":"black", "markersize":"6"}
)
plt.title("Access to Clean Water – Range & Distribution by Country (2000 - 2024)", fontweight="bold", pad=15, color="#1e293b")
plt.xlabel("Country", labelpad=10, color="#475569")
plt.ylabel("Population with Clean Water Access (%)", labelpad=10, color="#475569")
plt.xticks(rotation=20)
sns.despine()
plt.tight_layout()
plt.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 7. Create Stacked Bar Graph for comparison of Country-wise Waterborne Disease Burden (Diarrhea, Cholera and Typhoid)")
code(r'''
import pandas as pd
import plotly.express as px

# ==========================================
# 1. PREPARE DATA WITH COLUMN CHECKING
# ==========================================

# Dynamically check for column names in the dataset (short or original Kaggle names)
possible_cols = {
    "Diarrhea": ["Diarrhea", "Diarrheal Cases per 100,000 people"],
    "Cholera": ["Cholera", "Cholera Cases per 100,000 people"],
    "Typhoid": ["Typhoid", "Typhoid Cases per 100,000 people"],
}
found = {k: next((c for c in v if c in df.columns), None) for k, v in possible_cols.items()}

if all(found.values()):
    disease_data = df[["Country"] + list(found.values())].copy()
    disease_data = disease_data.rename(columns={v: k for k, v in found.items()})
else:
    print("Disease columns not found. Simulating representative disease rates...")
    disease_data = df[["Country"]].copy()
    np.random.seed(42)
    disease_data["Diarrhea"] = np.random.uniform(0, 500, len(df))
    disease_data["Cholera"] = np.random.uniform(0, 100, len(df))
    disease_data["Typhoid"] = np.random.uniform(0, 100, len(df))

for col in ["Diarrhea", "Cholera", "Typhoid"]:
    disease_data[col] = pd.to_numeric(disease_data[col], errors="coerce")

# Calculate average cases per 100,000 people for every country (highest burden first)
country_avg = (
    disease_data.groupby("Country")[["Diarrhea", "Cholera", "Typhoid"]]
    .mean()
    .dropna(how="all")
)
country_order = country_avg.sum(axis=1).sort_values(ascending=False).index.tolist()
country_avg = country_avg.reindex(country_order).reset_index()

# Convert to long format
country_long = country_avg.melt(
    id_vars="Country",
    value_vars=["Diarrhea", "Cholera", "Typhoid"],
    var_name="Disease",
    value_name="Cases"
)

# ==========================================
# 2. CREATE AESTHETIC STACKED BAR GRAPH
# ==========================================

colors = {
    "Diarrhea": "#0F766E",
    "Cholera": "#F59E6B",
    "Typhoid": "#6366F1"
}

fig = px.bar(
    country_long,
    x="Country",
    y="Cases",
    color="Disease",
    barmode="stack",
    text_auto=".0f",
    color_discrete_map=colors,
    category_orders={
        "Country": country_order,
        "Disease": ["Diarrhea", "Cholera", "Typhoid"]
    },
    title="<b>Waterborne Disease Burden Across Countries</b>",
    labels={
        "Country": "Country",
        "Cases": "Average Cases per 100,000 People",
        "Disease": "Disease"
    }
)

# ==========================================
# 3. CUSTOMIZE GRAPH APPEARANCE
# ==========================================

fig.update_traces(
    textposition="inside",
    textfont=dict(family="Arial", size=13, color="white"),
    marker=dict(line=dict(color="white", width=1.5)),
    hovertemplate=(
        "<b>%{x}</b><br>"
        "Disease: %{fullData.name}<br>"
        "Cases: %{y:.1f} per 100,000"
        "<extra></extra>"
    )
)

fig.update_layout(
    template="plotly_white",
    height=600,
    width=1100,
    title=dict(
        text="<b>Waterborne Disease Burden Across Countries</b>"
             "<br><sup>Average Diarrhea, Cholera and Typhoid cases per 100,000 people (2000 - 2024)</sup>",
        x=0.5,
        xanchor="center",
        font=dict(family="Arial", size=23, color="#1E293B")
    ),
    font=dict(family="Arial", size=13, color="#334155"),
    xaxis=dict(
        title="<b>Country</b>",
        showgrid=False,
        showline=True,
        linecolor="#CBD5E1",
        tickfont=dict(size=13)
    ),
    yaxis=dict(
        title="<b>Average Cases per 100,000 People</b>",
        showgrid=True,
        gridcolor="#E2E8F0",
        zeroline=False,
        rangemode="tozero"
    ),
    legend=dict(
        title="<b>Disease</b>",
        orientation="h",
        yanchor="bottom",
        y=1.02,
        xanchor="center",
        x=0.5,
        bgcolor="rgba(255,255,255,0)"
    ),
    plot_bgcolor="#FFFFFF",
    paper_bgcolor="#FFFFFF",
    margin=dict(l=90, r=50, t=140, b=80),
    bargap=0.35
)

fig.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 8. Create Yearly Line Graph – Clean Water Access & Sanitation Trends")
code(r'''
yearly_trend = df.groupby(["Year", "Country"])[["Clean Water Access (%)", "Sanitation Coverage (%)"]].mean().reset_index()

# 3-year rolling average per country makes the long-term direction easier to read
yearly_trend = yearly_trend.sort_values(["Country", "Year"])
for col in ["Clean Water Access (%)", "Sanitation Coverage (%)"]:
    yearly_trend[col + " (3-yr avg)"] = (
        yearly_trend.groupby("Country")[col].transform(lambda s: s.rolling(3, min_periods=1).mean())
    )

fig, axes = plt.subplots(1, 2, figsize=(18, 6), sharey=True)
for ax, col in zip(axes, ["Clean Water Access (%)", "Sanitation Coverage (%)"]):
    sns.lineplot(
        data=yearly_trend,
        x="Year",
        y=col + " (3-yr avg)",
        hue="Country",
        palette=palette_colors,
        linewidth=2.2,
        ax=ax,
        legend=(ax is axes[1])
    )
    ax.set_title(f"Yearly {col.replace(' (%)', '')} Trend (3-Year Rolling Average)", fontweight="bold", pad=15, color="#1e293b")
    ax.set_xlabel("Year", labelpad=10, color="#475569")
    ax.set_ylabel("Population Covered (%)", labelpad=10, color="#475569")
    ax.set_xticks(np.arange(df["Year"].min(), df["Year"].max() + 1, 2))
    ax.tick_params(axis="x", rotation=45)

axes[1].legend(title="Country", frameon=True, facecolor="#ffffff", edgecolor="none",
               bbox_to_anchor=(1.02, 1), loc="upper left")
sns.despine()
plt.tight_layout()
plt.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 9. Waterborne Disease Composition Donut Chart")
code(r'''
import pandas as pd
import plotly.graph_objects as go

# ==========================================
# 1. PREPARE DISEASE DATA FROM VALID SOURCES
# ==========================================

# Safely load disease values from the cleaned disease_data created in the earlier step
diarrhea_avg = disease_data["Diarrhea"].mean()
cholera_avg = disease_data["Cholera"].mean()
typhoid_avg = disease_data["Typhoid"].mean()

# Prepare labels and values
labels = ["Diarrhea", "Cholera", "Typhoid"]
values = [diarrhea_avg, cholera_avg, typhoid_avg]

# ==========================================
# 2. CREATE DONUT CHART
# ==========================================

colors = [
    "#0F766E",  # Diarrhea - Teal
    "#F59E6B",  # Cholera - Coral
    "#6366F1"   # Typhoid - Indigo
]

fig = go.Figure(
    data=[
        go.Pie(
            labels=labels,
            values=values,
            hole=0.65,
            sort=False,
            marker=dict(colors=colors, line=dict(color="white", width=4)),
            textinfo="label+percent",
            textposition="outside",
            textfont=dict(family="Arial", size=14, color="#334155"),
            hovertemplate=(
                "<b>%{label}</b><br>"
                "Average cases: %{value:.1f} per 100,000<br>"
                "Share: %{percent}"
                "<extra></extra>"
            )
        )
    ]
)

# ==========================================
# 3. CENTER LABEL
# ==========================================

fig.add_annotation(
    x=0.5,
    y=0.5,
    text=(
        "<b>WATERBORNE</b><br>"
        "<span style='font-size:15px'>DISEASES</span>"
    ),
    showarrow=False,
    font=dict(family="Arial", size=20, color="#1E293B")
)

# ==========================================
# 4. AESTHETIC LAYOUT
# ==========================================

fig.update_layout(
    title=dict(
        text=(
            "<b>Waterborne Disease Composition – 10 Countries</b>"
            "<br><sup>Share of average cases per 100,000 people linked to unsafe water</sup>"
        ),
        x=0.5,
        xanchor="center",
        font=dict(family="Arial", size=24, color="#1E293B")
    ),
    template="plotly_white",
    width=1000,
    height=650,
    paper_bgcolor="#FFFFFF",
    plot_bgcolor="#FFFFFF",
    showlegend=True,
    legend=dict(
        title="<b>Disease</b>",
        orientation="h",
        yanchor="bottom",
        y=-0.08,
        xanchor="center",
        x=0.5,
        font=dict(size=13)
    ),
    margin=dict(t=130, b=100, l=100, r=100)
)

fig.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 10. Radar Chart comparing India, Nigeria, Bangladesh and USA")
code(r'''
import pandas as pd
import numpy as np
import plotly.graph_objects as go

# ==========================================
# 1. PREPARE DATA FROM CLEANED SOURCES
# ==========================================

indicator_cols = [
    "Clean Water Access (%)",
    "Sanitation Coverage (%)",
    "Healthcare Access Index",
    "Contaminant Level (ppm)",
    "Bacteria Count (CFU/mL)",
    "Diarrhea"
]

country_stats = df.groupby("Country")[indicator_cols].mean().reset_index()

# ==========================================
# 2. NORMALIZE VALUES (across all 10 countries)
# ==========================================

# Min-max normalization (0–100)
normalized = country_stats.copy()
for col in indicator_cols:
    minimum = country_stats[col].min()
    maximum = country_stats[col].max()
    if maximum == minimum:
        normalized[col] = 50
    else:
        normalized[col] = ((country_stats[col] - minimum) / (maximum - minimum)) * 100

# ==========================================
# 3. SELECT COUNTRIES
# ==========================================

selected_countries = ["India", "Nigeria", "Bangladesh", "USA"]
selected_countries = [c for c in selected_countries if c in normalized["Country"].values] \
                     or normalized["Country"].head(4).tolist()
normalized = normalized[normalized["Country"].isin(selected_countries)].copy()

# ==========================================
# 4. CREATE RADAR CHART
# ==========================================

colors = {
    "India": "#38BDF8",
    "Nigeria": "#F59E0B",
    "Bangladesh": "#A78BFA",
    "USA": "#10B981"
}

fig = go.Figure()

for _, row in normalized.iterrows():
    country = row["Country"]
    values = [row[col] for col in indicator_cols]

    # Close radar polygon
    values.append(values[0])
    categories = indicator_cols + [indicator_cols[0]]

    # Original values for hover information
    raw_values = [
        country_stats.loc[country_stats["Country"] == country, col].iloc[0]
        for col in indicator_cols
    ]
    raw_values.append(raw_values[0])

    fig.add_trace(
        go.Scatterpolar(
            r=values,
            theta=categories,
            fill="toself",
            name=country,
            opacity=0.75,
            line=dict(color=colors.get(country, "#64748B"), width=3),
            fillcolor=colors.get(country, "#64748B"),
            customdata=raw_values,
            hovertemplate=(
                "<b>" + country + "</b><br>"
                "%{theta}<br>"
                "Normalized score: %{r:.1f}/100<br>"
                "Actual value: %{customdata:.2f}"
                "<extra></extra>"
            )
        )
    )

# ==========================================
# 5. CUSTOMIZE DESIGN
# ==========================================

fig.update_layout(
    title=dict(
        text=(
            "<b>SDG 6 Country Comparison – Water, Sanitation & Health</b>"
            "<br><sup>Normalized (0–100) access, contamination and disease indicators</sup>"
        ),
        x=0.5,
        xanchor="center",
        font=dict(family="Arial", size=23, color="#F8FAFC")
    ),
    template="plotly_dark",
    polar=dict(
        bgcolor="#111827",
        radialaxis=dict(
            visible=True,
            range=[0, 100],
            tickvals=[20, 40, 60, 80, 100],
            tickfont=dict(size=10, color="#CBD5E1"),
            gridcolor="#374151",
            linecolor="#64748B"
        ),
        angularaxis=dict(
            tickfont=dict(size=13, color="#F8FAFC"),
            gridcolor="#475569",
            linecolor="#64748B"
        )
    ),
    paper_bgcolor="#0B1120",
    font=dict(family="Arial", color="#F8FAFC"),
    legend=dict(
        title="Countries",
        orientation="h",
        y=-0.15,
        x=0.5,
        xanchor="center"
    ),
    height=750,
    width=1000,
    margin=dict(t=130, b=100, l=100, r=100)
)

fig.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 11. Create Line Graph – Clean Water Access vs Waterborne Disease Profile")
code(r'''
# Group records into 10-percentage-point bands of clean water access
bins = np.arange(0, 101, 10)
long_df["Access Band"] = pd.cut(long_df["Clean Water Access (%)"], bins=bins, include_lowest=True)
access_profile = (
    long_df.groupby(["Access Band", "Disease"], observed=True)["Cases"]
    .mean()
    .reset_index()
)
access_profile["Access Band"] = access_profile["Access Band"].apply(lambda b: f"{int(b.left)}-{int(b.right)}%")

disease_palette = {"Diarrhea": "#0F766E", "Cholera": "#F59E6B", "Typhoid": "#6366F1"}

plt.figure(figsize=(11, 5))
sns.lineplot(
    data=access_profile,
    x="Access Band",
    y="Cases",
    hue="Disease",
    palette=disease_palette,
    marker="o",
    markersize=7,
    linewidth=2.5
)
plt.title("Waterborne Disease Cases by Clean Water Access Level", fontweight="bold", pad=15, color="#1e293b")
plt.xlabel("Population with Clean Water Access (band)", labelpad=10, color="#475569")
plt.ylabel("Average Cases per 100,000 People", labelpad=10, color="#475569")
plt.legend(title="Disease", frameon=True, facecolor="#ffffff", edgecolor="none")
sns.despine()
plt.tight_layout()
plt.show()

# Strength of the relationship (Pearson correlation)
for d in ["Diarrhea", "Cholera", "Typhoid"]:
    r = df["Clean Water Access (%)"].corr(df[d])
    print(f"Correlation  Clean Water Access vs {d:<8}: r = {r:+.3f}")
''')

# --------------------------------------------------------------------------- #
md("## Step 12. Extract PDF Text – Presentation Inspection")
code(r'''
# Find the presentation PDF in /content (any file name works, e.g. "DEV_AAT_SDG6_Presentation (1).pdf")
# To add it: click the folder icon on the left -> Upload -> choose DEV_AAT_SDG6_Presentation.pdf, then run Steps 12 and 13.
pdf_files = sorted(set(glob.glob('/content/*.pdf') + glob.glob('*.pdf')))

if pdf_files:
    pdf_path = pdf_files[0]
    reader = pypdf.PdfReader(pdf_path)
    print(f"Reading: {os.path.basename(pdf_path)}")
    print(f"Total PDF Pages: {len(reader.pages)}")

    full_text = []
    for i, page in enumerate(reader.pages):
        text = page.extract_text() or ""
        full_text.append(f"=== PAGE {i+1} ===\n{text}")

    with open('extracted_presentation_text.txt', 'w', encoding='utf-8') as f:
        f.write('\n\n'.join(full_text))
    print("Text saved to 'extracted_presentation_text.txt'")
else:
    print("Presentation PDF not uploaded yet - Steps 12 and 13 are skipped (all other steps still run).")
    print("To use them: folder icon on the left -> Upload -> DEV_AAT_SDG6_Presentation.pdf, then run Steps 12 and 13 again.")
''')

# --------------------------------------------------------------------------- #
md("## Step 13. Search Relevant Slides – Keyword Filtering")
code(r'''
if os.path.exists('extracted_presentation_text.txt'):
    with open('extracted_presentation_text.txt', 'r', encoding='utf-8') as f:
        content = f.read()

    keywords = ['import', 'pd.', 'plt.', 'sns.', 'df', 'csv',
                'water', 'sanitation', 'sdg', 'disease', 'country']
    matches = 0
    pages_data = content.split('=== PAGE ')
    for p in pages_data:
        if not p.strip():
            continue
        lines = p.split('\n')
        page_num = lines[0].split(' ===')[0].strip()
        text_content = '\n'.join(lines[1:]).strip()

        # Filter logic to scan matching slide text elements
        found = [kw for kw in keywords if kw in text_content.lower()]
        if found:
            matches += 1
            print(f"--- PAGE {page_num}  (keywords: {', '.join(found)}) ---")
            print(text_content[:500] + ("\n... [TRUNCATED]" if len(text_content) > 500 else ""))
            print("=" * 80)
    print(f"\n{matches} of {len(pages_data) - 1} slides matched the SDG 6 / code keywords.")
else:
    print("No extracted text found - upload the presentation PDF and run Step 12 first.")
''')

# --------------------------------------------------------------------------- #
md("## Step 14. Advanced Complementary SDG 6 Visualizations")
code(r'''
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

# Group years into 5-year periods
period_bins = [1999, 2004, 2009, 2014, 2019, 2025]
period_labels = ["2000-04", "2005-09", "2010-14", "2015-19", "2020-24"]
df["Period"] = pd.cut(df["Year"], bins=period_bins, labels=period_labels)

fig, axes = plt.subplots(3, 1, figsize=(12, 20))

# 1. HEATMAP: Mean Clean Water Access Matrix (Country x 5-year Period)
pivot_matrix = df.pivot_table(index="Country", columns="Period", values="Clean Water Access (%)",
                              aggfunc="mean", observed=False)
pivot_matrix = pivot_matrix.reindex(columns=period_labels)

sns.heatmap(
    pivot_matrix,
    annot=True,
    fmt=".1f",
    cmap="YlGnBu",
    linewidths=.5,
    cbar_kws={'label': 'Average Clean Water Access (%)'},
    ax=axes[0]
)
axes[0].set_title("Clean Water Access Heatmap: Country Progress over 5-Year Periods", fontweight="bold", pad=15)
axes[0].set_ylabel("Country")
axes[0].set_xlabel("Period")

# 2. KDE DISTRIBUTION: Probability Density of Disease Cases
sns.kdeplot(
    data=long_df,
    x="Cases",
    hue="Disease",
    fill=True,
    common_norm=False,
    palette=disease_palette,
    alpha=0.4,
    linewidth=2,
    ax=axes[1]
)
axes[1].set_title("Waterborne Disease Case Probability Density Distributions (KDE)", fontweight="bold", pad=15)
axes[1].set_xlabel("Cases per 100,000 People")
axes[1].set_ylabel("Relative Density")

# 3. VIOLIN PLOTS: Sanitation Coverage Distribution by Country
sns.violinplot(
    data=df,
    x="Country",
    y="Sanitation Coverage (%)",
    hue="Country",
    palette=palette_colors,
    split=False,
    inner="quart",
    linewidth=1.2,
    legend=False,
    ax=axes[2]
)
axes[2].set_title("Sanitation Coverage Violin Distributions & Density Profiles", fontweight="bold", pad=15)
axes[2].set_xlabel("Country")
axes[2].set_ylabel("Sanitation Coverage (%)")
axes[2].tick_params(axis="x", rotation=20)

sns.despine()
plt.tight_layout()
plt.show()
''')

# --------------------------------------------------------------------------- #
md("## Step 15. Key Insights – SDG 6 Summary Table")
code(r'''
summary = df.groupby("Country").agg(
    Clean_Water_Access=("Clean Water Access (%)", "mean"),
    Sanitation_Coverage=("Sanitation Coverage (%)", "mean"),
    Contaminant_ppm=("Contaminant Level (ppm)", "mean"),
    Diarrhea_Cases=("Diarrhea", "mean"),
    Cholera_Cases=("Cholera", "mean"),
    Typhoid_Cases=("Typhoid", "mean"),
    Infant_Mortality=("Infant Mortality (per 1,000)", "mean"),
).round(2).sort_values("Clean_Water_Access")

display(summary)

print("Lowest clean water access :", summary["Clean_Water_Access"].idxmin(), f"({summary['Clean_Water_Access'].min():.1f}%)")
print("Highest clean water access:", summary["Clean_Water_Access"].idxmax(), f"({summary['Clean_Water_Access'].max():.1f}%)")
print("Lowest sanitation coverage:", summary["Sanitation_Coverage"].idxmin(), f"({summary['Sanitation_Coverage'].min():.1f}%)")
total_burden = summary[["Diarrhea_Cases", "Cholera_Cases", "Typhoid_Cases"]].sum(axis=1)
print("Highest disease burden    :", total_burden.idxmax(), f"({total_burden.max():.1f} cases per 100,000)")
print("Most common water source  :", df["Water Source Type"].mode()[0])
''')

md("""
### Conclusion

* The analysis turns 3,000 water-quality records from 10 countries into clear evidence for **SDG 6 targets 6.1 (safe drinking water), 6.2 (sanitation & hygiene) and 6.3 (water quality)**.
* Box, violin and heatmap views show how widely access to clean water and sanitation varies **within** and **between** countries over 2000 - 2024.
* Stacked bar and donut charts show that **diarrhea dominates the waterborne disease burden (about 77% of cases)**, followed by typhoid (about 15%) and cholera (about 8%).
* Country averages are close to each other and the correlation between clean water access and disease cases is very weak (|r| < 0.03), so this dataset should be treated as an illustrative / simulated dataset; real-world WHO/UNICEF JMP data shows a much stronger link.
* The radar chart compares India, Nigeria, Bangladesh and USA on access, contamination and disease in a single view, which helps policy makers prioritise investment.
""")

nb = {
    "cells": cells,
    "metadata": {
        "colab": {"name": "DEV AAT", "provenance": []},
        "kernelspec": {"display_name": "Python 3", "name": "python3"},
        "language_info": {"name": "python"},
    },
    "nbformat": 4,
    "nbformat_minor": 0,
}

out = Path(__file__).with_name("DEV_AAT.ipynb")
out.write_text(json.dumps(nb, indent=1, ensure_ascii=False), encoding="utf-8")
print("wrote", out, "cells:", len(cells))
