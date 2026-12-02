"""Builds dataset/SDG6_Water_Pollution_Disease_Dataset.xlsx from the Kaggle CSV."""
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
CSV = HERE / "dataset" / "water_pollution_disease.csv"
OUT = HERE / "dataset" / "SDG6_Water_Pollution_Disease_Dataset.xlsx"

# "None" is a real treatment category, so it must not become NaN
df = pd.read_csv(CSV, keep_default_na=False, na_values=[""])

descriptions = {
    "Country": ("Text", "-", "Country where the data was collected (10 countries)"),
    "Region": ("Text", "-", "Region within the country (North, South, East, West, Central)"),
    "Year": ("Integer", "year", "Year the data was recorded (2000-2024)"),
    "Water Source Type": ("Text", "-", "Type of water source: River, Well, Tap, Lake, Spring, Pond"),
    "Contaminant Level (ppm)": ("Number", "ppm", "Level of pollutants in parts per million"),
    "pH Level": ("Number", "pH", "Acidity / alkalinity of the water (6.0-8.5)"),
    "Turbidity (NTU)": ("Number", "NTU", "Cloudiness of the water (Nephelometric Turbidity Units)"),
    "Dissolved Oxygen (mg/L)": ("Number", "mg/L", "Oxygen dissolved in water, crucial for aquatic life"),
    "Nitrate Level (mg/L)": ("Number", "mg/L", "Concentration of nitrates, which can affect human health"),
    "Lead Concentration (µg/L)": ("Number", "µg/L", "Amount of lead present in the water"),
    "Bacteria Count (CFU/mL)": ("Integer", "CFU/mL", "Bacterial colonies per millilitre"),
    "Water Treatment Method": ("Text", "-", "Chlorination, Filtration, Boiling or None"),
    "Access to Clean Water (% of Population)": ("Number", "%", "Share of population with clean water access (SDG 6.1)"),
    "Diarrheal Cases per 100,000 people": ("Integer", "per 100k", "Diarrhea incidence"),
    "Cholera Cases per 100,000 people": ("Integer", "per 100k", "Cholera incidence"),
    "Typhoid Cases per 100,000 people": ("Integer", "per 100k", "Typhoid incidence"),
    "Infant Mortality Rate (per 1,000 live births)": ("Number", "per 1,000", "Infant deaths per 1,000 live births"),
    "GDP per Capita (USD)": ("Integer", "USD", "Economic output per person"),
    "Healthcare Access Index (0-100)": ("Number", "index", "Access to healthcare services (0 = none, 100 = full)"),
    "Urbanization Rate (%)": ("Number", "%", "Share of population living in urban areas"),
    "Sanitation Coverage (% of Population)": ("Number", "%", "Share of population with sanitation facilities (SDG 6.2)"),
    "Rainfall (mm per year)": ("Integer", "mm/year", "Annual rainfall"),
    "Temperature (°C)": ("Number", "°C", "Average temperature"),
    "Population Density (people per km²)": ("Integer", "people/km²", "People per square kilometre"),
}
dictionary = pd.DataFrame(
    [(c, *descriptions.get(c, ("", "", ""))) for c in df.columns],
    columns=["Column", "Data Type", "Unit", "Description"],
)
dictionary.insert(0, "#", range(1, len(dictionary) + 1))

access = "Access to Clean Water (% of Population)"
sanit = "Sanitation Coverage (% of Population)"
dia, cho, typ = ("Diarrheal Cases per 100,000 people", "Cholera Cases per 100,000 people",
                 "Typhoid Cases per 100,000 people")

country_summary = df.groupby("Country").agg(
    Records=("Year", "size"),
    **{"Avg Clean Water Access (%)": (access, "mean"),
       "Avg Sanitation Coverage (%)": (sanit, "mean"),
       "Avg Contaminant Level (ppm)": ("Contaminant Level (ppm)", "mean"),
       "Avg Bacteria Count (CFU/mL)": ("Bacteria Count (CFU/mL)", "mean"),
       "Avg Diarrhea per 100k": (dia, "mean"),
       "Avg Cholera per 100k": (cho, "mean"),
       "Avg Typhoid per 100k": (typ, "mean"),
       "Avg Infant Mortality (per 1,000)": ("Infant Mortality Rate (per 1,000 live births)", "mean"),
       "Avg Healthcare Access Index": ("Healthcare Access Index (0-100)", "mean"),
       "Avg GDP per Capita (USD)": ("GDP per Capita (USD)", "mean")},
).round(2).sort_values("Avg Clean Water Access (%)").reset_index()

yearly = df.groupby("Year").agg(
    Records=("Country", "size"),
    **{"Avg Clean Water Access (%)": (access, "mean"),
       "Avg Sanitation Coverage (%)": (sanit, "mean"),
       "Avg Diarrhea per 100k": (dia, "mean"),
       "Avg Cholera per 100k": (cho, "mean"),
       "Avg Typhoid per 100k": (typ, "mean")},
).round(2).reset_index()

source_summary = df.groupby("Water Source Type").agg(
    Records=("Country", "size"),
    **{"Avg Contaminant Level (ppm)": ("Contaminant Level (ppm)", "mean"),
       "Avg Bacteria Count (CFU/mL)": ("Bacteria Count (CFU/mL)", "mean"),
       "Avg Turbidity (NTU)": ("Turbidity (NTU)", "mean"),
       "Avg Lead (µg/L)": ("Lead Concentration (µg/L)", "mean"),
       "Avg Diarrhea per 100k": (dia, "mean")},
).round(2).sort_values("Records", ascending=False).reset_index()

disease_long = df.melt(
    id_vars=["Country", "Region", "Year", "Water Source Type", "Water Treatment Method", access, sanit],
    value_vars=[dia, cho, typ], var_name="Disease", value_name="Cases per 100,000",
)
disease_long["Disease"] = disease_long["Disease"].str.split(" ").str[0].replace({"Diarrheal": "Diarrhea"})

about = pd.DataFrame({
    "Item": ["Project", "SDG", "Dataset", "Kaggle URL", "Author", "Licence", "Records", "Columns",
             "Countries", "Years", "", "Sheet: Raw_Data", "Sheet: Data_Dictionary", "Sheet: Country_Summary",
             "Sheet: Yearly_Trend", "Sheet: Water_Source_Summary", "Sheet: Disease_Long"],
    "Details": ["DEV AAT – SDG 6 Clean Water & Sanitation analysis",
                "UN Sustainable Development Goal 6 – Clean Water and Sanitation (targets 6.1, 6.2, 6.3)",
                "Water Pollution & Disease (water_pollution_disease.csv)",
                "https://www.kaggle.com/datasets/khushikyad001/water-pollution-and-disease",
                "Khushi Yadav (Kaggle)", "MIT", f"{len(df):,}", str(df.shape[1]),
                ", ".join(sorted(df["Country"].unique())), f"{df['Year'].min()} - {df['Year'].max()}", "",
                "All original records exactly as downloaded from Kaggle",
                "Meaning, unit and type of each of the 24 columns",
                "Average indicators per country (sorted by clean water access)",
                "Average access, sanitation and disease per year (all countries)",
                "Water quality by source type (River, Well, Tap, Lake, Spring, Pond)",
                "Disease columns reshaped to long format (one row per record per disease)"],
})

sheets = {
    "About": about, "Raw_Data": df, "Data_Dictionary": dictionary, "Country_Summary": country_summary,
    "Yearly_Trend": yearly, "Water_Source_Summary": source_summary, "Disease_Long": disease_long,
}

header_fill = PatternFill("solid", fgColor="0F766E")
header_font = Font(bold=True, color="FFFFFF")

with pd.ExcelWriter(OUT, engine="openpyxl") as xw:
    for name, frame in sheets.items():
        frame.to_excel(xw, sheet_name=name, index=False)
        ws = xw.sheets[name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.freeze_panes = "A2"
        if name != "About":
            ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(frame.columns, start=1):
            width = max(len(str(col)), *(len(str(v)) for v in frame[col].head(200))) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(max(width, 10), 60 if name != "About" else 95)

print("wrote", OUT)
for name, frame in sheets.items():
    print(f"  {name:<22} {frame.shape[0]:>5} rows x {frame.shape[1]} cols")
sys.exit(0)
