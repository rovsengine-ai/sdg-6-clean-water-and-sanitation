"""Computes chart data (data.json) and renders the two non-native charts (box plot, heatmap)."""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns

HERE = Path(__file__).parent
CSV = HERE.parent / "dataset" / "water_pollution_disease.csv"
IMG = HERE / "img"
IMG.mkdir(exist_ok=True)

df = pd.read_csv(CSV, keep_default_na=False, na_values=[""])
df = df.rename(columns={
    "Access to Clean Water (% of Population)": "Access",
    "Sanitation Coverage (% of Population)": "Sanitation",
    "Diarrheal Cases per 100,000 people": "Diarrhea",
    "Cholera Cases per 100,000 people": "Cholera",
    "Typhoid Cases per 100,000 people": "Typhoid",
    "Healthcare Access Index (0-100)": "Healthcare",
    "Contaminant Level (ppm)": "Contaminant",
    "Bacteria Count (CFU/mL)": "Bacteria",
})
D = ["Diarrhea", "Cholera", "Typhoid"]

# Stacked bar: country averages sorted by total burden
ca = df.groupby("Country")[D].mean()
ca = ca.loc[ca.sum(axis=1).sort_values(ascending=False).index].round(1)

# Yearly global averages
yr = df.groupby("Year")[["Access", "Sanitation"]].mean().round(1)

# Access band profile
bands = pd.cut(df["Access"], bins=np.arange(30, 101, 10), include_lowest=True)
prof = df.groupby(bands, observed=True)[D].mean().round(1)
band_labels = [f"{int(round(b.left))}-{int(b.right)}%" for b in prof.index]

# Radar: min-max normalised across all 10 countries
ind = ["Access", "Sanitation", "Healthcare", "Contaminant", "Bacteria", "Diarrhea"]
cs = df.groupby("Country")[ind].mean()
norm = ((cs - cs.min()) / (cs.max() - cs.min()) * 100).round(1)
radar_countries = ["India", "Nigeria", "Bangladesh", "USA"]

means = df[D].mean()
summary = {
    "rows": int(len(df)), "cols": int(df.shape[1]),
    "countries": sorted(df["Country"].unique().tolist()),
    "year_min": int(df["Year"].min()), "year_max": int(df["Year"].max()),
    "access_mean": round(float(df["Access"].mean()), 1),
    "sanitation_mean": round(float(df["Sanitation"].mean()), 1),
    "disease_mean": {d: round(float(means[d]), 1) for d in D},
    "disease_share": {d: round(float(means[d] / means.sum() * 100), 1) for d in D},
    "corr": {d: round(float(df["Access"].corr(df[d])), 3) for d in D},
    "access_by_country": df.groupby("Country")["Access"].mean().round(1).sort_values().to_dict(),
    "sanitation_by_country": df.groupby("Country")["Sanitation"].mean().round(1).sort_values().to_dict(),
    "top_source": df["Water Source Type"].mode()[0],
    "source_counts": df["Water Source Type"].value_counts().to_dict(),
}

data = {
    "summary": summary,
    "stacked": {"countries": ca.index.tolist(), "series": {d: ca[d].tolist() for d in D},
                "totals": ca.sum(axis=1).round(1).tolist()},
    "yearly": {"years": [str(y) for y in yr.index], "access": yr["Access"].tolist(),
               "sanitation": yr["Sanitation"].tolist()},
    "profile": {"bands": band_labels, "series": {d: prof[d].tolist() for d in D}},
    "radar": {"labels": ["Clean Water Access", "Sanitation", "Healthcare Access",
                         "Contaminant Level", "Bacteria Count", "Diarrhea Cases"],
              "series": {c: norm.loc[c].tolist() for c in radar_countries}},
}
(HERE / "data.json").write_text(json.dumps(data, indent=1), encoding="utf-8")

# ---------- images (palette matches the deck) ----------
plt.rcParams.update({"font.family": "Calibri", "font.size": 13, "axes.edgecolor": "#CBD5E1",
                     "axes.labelcolor": "#334155", "xtick.color": "#475569", "ytick.color": "#475569"})
countries = sorted(df["Country"].unique())
pal = dict(zip(countries, ["#0F766E", "#22A6C9", "#0B3C5D", "#F59E6B", "#6366F1",
                           "#F2B134", "#14B8A6", "#64748B", "#E76F51", "#3B82F6"]))

order = df.groupby("Country")["Access"].median().sort_values().index
fig, ax = plt.subplots(figsize=(10, 5.2), dpi=200)
sns.boxplot(data=df, x="Country", y="Access", hue="Country", order=order, palette=pal, legend=False,
            width=0.55, linewidth=1.2, showmeans=True, ax=ax,
            meanprops={"marker": "o", "markerfacecolor": "white", "markeredgecolor": "#0F172A", "markersize": 6})
ax.set_xlabel("")
ax.set_ylabel("Population with clean water access (%)")
ax.tick_params(axis="x", rotation=20)
ax.grid(axis="y", color="#E2E8F0")
ax.set_axisbelow(True)
sns.despine()
fig.tight_layout()
fig.savefig(IMG / "boxplot_access.png", facecolor="white")
plt.close(fig)

df["Period"] = pd.cut(df["Year"], bins=[1999, 2004, 2009, 2014, 2019, 2025],
                      labels=["2000-04", "2005-09", "2010-14", "2015-19", "2020-24"])
pivot = df.pivot_table(index="Country", columns="Period", values="Access", aggfunc="mean", observed=False)
fig, ax = plt.subplots(figsize=(6.4, 5.6), dpi=200)
sns.heatmap(pivot, annot=True, fmt=".0f", cmap="YlGnBu", linewidths=0.6, linecolor="white",
            cbar_kws={"label": "Avg clean water access (%)"}, ax=ax, annot_kws={"size": 12})
ax.set_xlabel("")
ax.set_ylabel("")
ax.tick_params(axis="x", rotation=0)
fig.tight_layout()
fig.savefig(IMG / "heatmap_access.png", facecolor="white")
plt.close(fig)

print(json.dumps(summary, indent=1)[:1500])
print("stacked:", data["stacked"]["countries"], data["stacked"]["totals"])
print("profile:", data["profile"])
