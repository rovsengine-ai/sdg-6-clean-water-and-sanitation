import copy, sys
from pptx import Presentation
from pptx.util import Emu
from PIL import Image
from pptx.oxml.ns import qn

REF, OUT, FIG = sys.argv[1], sys.argv[2], sys.argv[3]
REPO = "https://github.com/rovsengine-ai/sdg-6-clean-water-and-sanitation"
COLAB = "https://colab.research.google.com/drive/1u3yaDCyDhLOVnEsstCd4MbtbMrJfMhqu?usp=sharing"
prs = Presentation(REF)
S = list(prs.slides)

def shp(slide, name):
    for s in slide.shapes:
        if s.name == name:
            return s
    raise KeyError(name)

def set_lines(shape, lines, bullet=None):
    """Replace paragraphs, reusing first paragraph's pPr and first run's rPr."""
    tf = shape.text_frame
    p0 = tf.paragraphs[0]._p
    if bullet is None:
        bullet = tf.text.lstrip().startswith("•")
    r0 = p0.find(qn("a:r"))
    rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None and r0.find(qn("a:rPr")) is not None else None
    ppr = p0.find(qn("a:pPr"))
    ppr = copy.deepcopy(ppr) if ppr is not None else None
    # paragraph spacing of 2nd paragraph (if any) for consistency
    txBody = p0.getparent()
    for p in list(txBody.findall(qn("a:p"))):
        txBody.remove(p)
    for line in lines:
        p = copy.deepcopy(p0)
        for ch in list(p):
            if ch.tag != qn("a:pPr"):
                p.remove(ch)
        parts = line.split("\v")
        for k, part in enumerate(parts):
            if k:
                br = p.makeelement(qn("a:br"), {})
                if rpr is not None:
                    br.append(copy.deepcopy(rpr))
                p.append(br)
            r = p.makeelement(qn("a:r"), {})
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            t = r.makeelement(qn("a:t"), {})
            t.text = (("• " if (bullet and k == 0) else "") + part)
            r.append(t)
            p.append(r)
        txBody.append(p)

def set_text(slide, name, *lines, bullet=None):
    set_lines(shp(slide, name), list(lines), bullet)

def swap_pic(slide, name, img, box=None):
    old = shp(slide, name)
    x, y, w, h = box or (old.left, old.top, old.width, old.height)
    iw, ih = Image.open(img).size
    sc = min(w / iw, h / ih)
    nw, nh = int(iw * sc), int(ih * sc)
    pic = slide.shapes.add_picture(img, x + (w - nw) // 2, y + (h - nh) // 2, nw, nh)
    old._element.getparent().remove(old._element)
    return pic

IN = 914400
def B(x, y, w, h): return (int(x * IN), int(y * IN), int(w * IN), int(h * IN))
F = lambda n: f"{FIG}/{n}"

TITLE = "SDG 6 – CLEAN WATER AND SANITATION"

# 1 cover
s = S[0]
set_text(s, "TextBox 6", TITLE)
set_text(s, "TextBox 9", "SHIVANSHU (1WA24CS269)  •  SHRESHTHABA GOHIL (1WA24CS274)\vSHREYANSH AGRAWAL (1WA24CS278)  •  SYED ASGAR (1WA24CS308)", bullet=False)
set_text(s, "TextBox 11", "Mrs. Rachna M.S  |  Assistant Professor, BMSCE", bullet=False)

# 2 abstract
set_text(S[1], "TextBox 3",
  "Study of clean water access, sanitation coverage, water quality and waterborne disease in 10 countries from 2000 to 2024.",
  "Countries: USA, India, China, Brazil, Nigeria, Bangladesh, Mexico, Indonesia, Pakistan and Ethiopia (5 regions each).",
  "Source: Kaggle Water Pollution & Disease dataset – 3,000 records × 24 columns (MIT licence).",
  "Disease columns reshaped wide-to-long into 9,000 Disease/Cases rows; 0 missing values and 0 duplicates after checks.",
  "Python, pandas, NumPy, Matplotlib, Seaborn and Plotly were used in Google Colab for exploration and visualization.",
  "Main findings: clean water access 64.6%, sanitation 60.4%; diarrhea is 77.3% of waterborne cases; access–disease correlation |r| < 0.03.")

# 3 introduction
set_text(S[2], "TextBox 3",
  "Safe drinking water and sanitation are basic human rights and a foundation for public health.",
  "Unsafe water and poor sanitation spread diarrhea, cholera and typhoid, and raise infant mortality.",
  "UN SDG 6 aims to ensure availability and sustainable management of water and sanitation for all by 2030.",
  "The project explores how access, sanitation, water quality and disease differ between countries and over time.",
  "Record-level data with 24 variables is hard to read as tables; visualization reveals gaps, trends and disease patterns.",
  "Scope: 10 countries, 2000–2024; dataset is illustrative and should be validated against WHO/UNICEF JMP data.")

# 4 problem statement
set_text(S[3], "TextBox 3", "Unsafe water and poor sanitation still cause a large share of global disease, and SDG 6 progress is uneven. Raw records with 24 water-quality, access and health variables make it hard to see where the gaps are.", bullet=False)
set_text(S[3], "TextBox 4", "Research question: How do clean water access, sanitation coverage and water quality vary across 10 countries from 2000 to 2024, and is higher access to clean water linked to fewer diarrhea, cholera and typhoid cases?", bullet=False)

# 5 objectives
set_text(S[4], "TextBox 3",
  "Download the Kaggle dataset automatically with kagglehub and load 3,000 records.",
  "Clean and standardise columns, keep “None” as a valid treatment category.",
  "Reshape the three disease columns from wide to long format.",
  "Compare countries on clean water access and sanitation coverage.",
  "Study yearly trends and five-year country progress.")
set_text(S[4], "TextBox 4",
  "Quantify the burden of diarrhea, cholera and typhoid by country.",
  "Show the overall composition of waterborne disease cases.",
  "Test whether higher clean water access means fewer disease cases.",
  "Compare India, Nigeria, Bangladesh and USA on six indicators.",
  "Summarise key SDG 6 insights in a country summary table.")

# 6 dataset
s = S[5]
set_text(s, "TextBox 3",
  "Dataset: Water Pollution & Disease (water_pollution_disease.csv)",
  "Portal: Kaggle (khushikyad001), MIT licence",
  "Period: 2000 – 2024; 101–142 records per year",
  "10 countries × 5 regions (North, South, East, West, Central)",
  "Raw file: 3,000 rows × 24 columns; 0 missing, 0 duplicates",
  "Long table: 9,000 rows × 9 columns (Disease / Cases)")
set_text(s, "TextBox 4", "Key attributes", bullet=False)
set_text(s, "TextBox 5",
  "Country, Region — categorical",
  "Year — integer (2000–2024)",
  "Water Source, Treatment — categorical",
  "Water quality (pH, lead, bacteria …) — numerical",
  "Clean Water Access, Sanitation — % of population",
  "Diarrhea, Cholera, Typhoid — cases per 100,000")
set_text(s, "TextBox 6", "Data source", bullet=False)
set_text(s, "TextBox 7", "kaggle.com/datasets/khushikyad001/water-pollution-and-disease\vGitHub: github.com/rovsengine-ai/sdg-6-clean-water-and-sanitation", bullet=False)

# 7 tools
set_text(S[6], "TextBox 3",
  "Python 3 — programming language for the analysis workflow.",
  "Google Colab / Jupyter notebook — execution environment for code and visual output.",
  "kagglehub, os, glob, shutil — download the public Kaggle dataset into the workspace.",
  "pandas — read CSV, rename columns, melt wide-to-long, group, pivot and bin data.",
  "NumPy — numerical arrays, access bands and min–max normalisation.",
  "Matplotlib and Seaborn — box, line, heatmap, KDE and violin plots.",
  "Plotly — interactive stacked bar, donut and radar charts with hover values.")

# 8 preprocessing
s = S[7]
set_text(s, "TextBox 3",
  "Loaded the CSV with keep_default_na=False so the treatment “None” is not read as missing.",
  "Stripped and shortened column names (e.g. Clean Water Access (%), Diarrhea).",
  "Melted Diarrhea, Cholera and Typhoid into one Disease / Cases layout.",
  "Removed duplicates, filled numeric gaps with the median, cast Year to integer.",
  "Converted Cases to numeric and sorted both tables by Year and Country.",
  "Created 3-year rolling averages, 5-year periods and 10% clean water access bands.",
  "Min–max normalised six indicators (0–100) for the radar chart.")
set_text(s, "TextBox 4", "Cleaning summary", bullet=False)
set_text(s, "TextBox 5",
  "Records loaded: 3,000 (24 columns)",
  "Missing values: 0",
  "Duplicate records: 0",
  "No-treatment records kept: 747 (24.9%)",
  "Long table: 9,000 rows × 9 columns")
set_text(s, "TextBox 6", "Note: all values lie in valid ranges (pH 6.0–8.5, access 20–100%), so no rows were removed.", bullet=False)

# 9 univariate – distribution
s = S[8]
set_text(s, "TextBox 1", "EDA: Univariate Analysis – Distribution", bullet=False)
swap_pic(s, "Picture 12", F("fig01.png"), B(0.55, 1.3, 6.15, 3.5))
swap_pic(s, "Picture 13", F("fig07b.png"), B(6.85, 1.3, 5.95, 3.5))
set_text(s, "TextBox 5", "Box plot – Clean water access by country", bullet=False)
set_text(s, "TextBox 6", "Medians: Pakistan 61.7% (lowest) to China 67.4% (highest).", "Every country spans ~30–100%; IQR 33–37 points.")
set_text(s, "TextBox 7", "Density curves – disease cases (KDE)", bullet=False)
set_text(s, "TextBox 8", "Means: diarrhea 249.8, typhoid 49.3, cholera 24.3 per 100k.", "Flat, near-uniform shapes (skew ≈ 0).")

# 10 univariate – density & composition
s = S[9]
swap_pic(s, "Picture 12", F("fig07c.png"), B(0.55, 1.2, 6.15, 3.6))
swap_pic(s, "Picture 13", F("fig04.png"), B(7.0, 1.15, 5.8, 3.65))
set_text(s, "TextBox 5", "Violin distribution – sanitation coverage", bullet=False)
set_text(s, "TextBox 6", "Lowest median: Mexico 54.3%; highest: China 64.5%.", "Broad violins from ~20% to 100% in every country.")
set_text(s, "TextBox 7", "Waterborne disease composition – donut chart", bullet=False)
set_text(s, "TextBox 8", "Diarrhea 77.3%, Typhoid 15.2%, Cholera 7.5%.", "Diarrhea dominates the waterborne burden.")

# 11 bivariate – disease burden by country
s = S[10]
set_text(s, "TextBox 1", "EDA: Bivariate Analysis – Disease Burden by Country", bullet=False)
swap_pic(s, "Picture 11", F("fig02.png"))
set_text(s, "TextBox 5",
  "Highest total burden: Brazil 337.3 and Mexico 331.7 cases per 100,000.",
  "Lowest: USA 313.0 and China 314.9.",
  "Diarrhea is the largest segment everywhere (240–261 cases).",
  "Conclusion: only ~24 cases separate highest and lowest; composition is nearly identical.")
set_text(s, "TextBox 6", "Average diarrhea, cholera and typhoid cases per 100,000 (stacked bars)", bullet=False)

# 12 bivariate – yearly trends
s = S[11]
set_text(s, "TextBox 1", "EDA: Bivariate Analysis – Yearly Access & Sanitation Trends", bullet=False)
swap_pic(s, "Picture 9", F("fig03.png"), B(0.4, 1.5, 7.4, 4.5))
set_text(s, "TextBox 5",
  "3-year rolling averages of clean water access and sanitation, 2000–2024.",
  "Yearly water access ranges from 59.8% (2004) to 67.1% (2003).",
  "Sanitation ranges from 56.5% (2010) to 64.9% (2024).",
  "Lines cross repeatedly – no steady upward trend in this dataset.")

# 13 bivariate – access vs disease
s = S[12]
set_text(s, "TextBox 1", "EDA: Bivariate Analysis – Clean Water Access vs Disease", bullet=False)
swap_pic(s, "Picture 9", F("fig06.png"))
set_text(s, "TextBox 5",
  "Average cases per 10% clean water access band.",
  "Diarrhea varies only 242.8–260.3; cholera and typhoid nearly flat.",
  "Pearson r: diarrhea +0.009, cholera +0.023, typhoid −0.015.",
  "No real link here – unlike real WHO data, so the dataset is illustrative.")

# 14 multivariate – heatmap
s = S[13]
set_text(s, "TextBox 1", "EDA: Multivariate Analysis – Clean Water Access Heatmap", bullet=False)
swap_pic(s, "Picture 9", F("fig07a.png"), B(0.4, 1.4, 7.4, 4.8))
set_text(s, "TextBox 5",
  "Average clean water access for each country and 5-year period.",
  "Lowest cell: India 2010–14 (58.6%); highest: USA 2010–14 (70.3%).",
  "Mexico rose 60.2% → 69.5% and Pakistan 60.2% → 69.1% by 2020–24.",
  "USA fell 70.3% → 61.0%; progress is uneven, not steady.")

# 15 multivariate – radar
s = S[14]
set_text(s, "TextBox 1", "EDA: Multivariate Analysis – SDG 6 Radar Chart", bullet=False)
swap_pic(s, "Picture 8", F("fig05.png"), B(0.6, 1.2, 7.1, 5.6))
set_text(s, "TextBox 5",
  "Six indicators normalised 0–100: water, sanitation, healthcare, contaminant, bacteria, diarrhea.",
  "India: highest water access (65.5%) but highest diarrhea (254.1).",
  "Nigeria: best healthcare index, lowest water access; Bangladesh: best sanitation, most contamination.",
  "USA has the lowest diarrhea. Read as a ranking, not size of difference.")

# 16 statistical summary
s = S[15]
set_text(s, "TextBox 3", "Measures of central tendency", bullet=False)
set_text(s, "TextBox 5", "Measures of dispersion", bullet=False)
def fill_table(tbl_shape, rows):
    t = tbl_shape.table
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            p = cell.text_frame.paragraphs[0]
            if p.runs:
                p.runs[0].text = val
                for r in p.runs[1:]:
                    r._r.getparent().remove(r._r)
            else:
                p.text = val
hdr = ["Measure", "Clean Water (%)", "Sanitation (%)", "Diarrhea (per 100k)", "Typhoid (per 100k)"]
fill_table(shp(s, "Table 4"), [hdr,
  ["Mean", "64.61", "60.37", "249.78", "49.27"],
  ["Median", "64.78", "60.58", "248.0", "49.0"],
  ["Mode", "66", "48", "386", "56"],
  ["5% trimmed mean", "64.58", "60.42", "249.67", "49.27"],
  ["Skewness", "0.018", "−0.026", "0.012", "0.016"]])
fill_table(shp(s, "Table 6"), [hdr,
  ["Minimum", "30.01", "20.01", "0", "0"],
  ["Maximum", "99.99", "99.99", "499", "99"],
  ["IQR", "35.28", "39.98", "254.0", "51.0"],
  ["Variance", "412.4", "536.4", "20768.1", "840.1"],
  ["Standard deviation", "20.31", "23.16", "144.11", "28.98"],
  ["Coefficient of variation", "31.4%", "38.4%", "57.7%", "58.8%"]])
set_text(s, "TextBox 7", "Means ≈ medians and skewness ≈ 0 for all variables; disease counts vary far more (CV ~58%) than access and sanitation.", bullet=False)

# 17 SDG
set_text(S[16], "TextBox 3",
  "SDG 6 – Clean Water and Sanitation (primary): Target 6.1 water access avg 64.6%; Target 6.2 sanitation avg 60.4%; Target 6.3 water quality – lead 10.05 µg/L avg, 24.9% records with no treatment.",
  "SDG 3 – Good Health and Well-being: diarrhea is 77.3% of waterborne cases; infant mortality avg 50.8 per 1,000 live births (Targets 3.2, 3.3).",
  "SDG 10 – Reduced Inequalities: within-country gaps (IQR > 33 points) are far larger than between countries, so sub-national monitoring is needed.",
  "Policy link: priority on water access in Pakistan, Nigeria, Ethiopia; sanitation in Mexico; disease prevention in Brazil and Mexico.")

# 18 conclusion
set_text(S[17], "TextBox 3",
  "Average clean water access 64.6% and sanitation 60.4% – about a third lack safe water.",
  "Country range is narrow: Pakistan 63.4% to China 66.5% (water); Mexico 57.3% to China 62.8% (sanitation).",
  "Diarrhea dominates (77.3%); Brazil has the highest burden (337.3), USA the lowest (313.0).",
  "No steady improvement over 2000–2024; country progress across 5-year periods is uneven.",
  "Within-country spread (IQR 33–37 points) far exceeds between-country differences.")
set_text(S[17], "TextBox 4",
  "Relationships: clean water access vs disease correlations all |r| < 0.03.",
  "Anomalies: near-uniform distributions and weak links suggest a simulated/illustrative dataset.",
  "Limitations: record-level data (3–22 records per country-year), no official statistics, correlation ≠ causation.",
  "Future scope: apply pipeline to WHO/UNICEF JMP data, add regression models and an interactive map dashboard.")

# 19 references
set_text(S[18], "TextBox 3",
  "Kaggle, Water Pollution and Disease: https://www.kaggle.com/datasets/khushikyad001/water-pollution-and-disease",
  "United Nations, SDG 6 – Clean Water and Sanitation: https://sdgs.un.org/goals/goal6",
  "WHO/UNICEF Joint Monitoring Programme (JMP): https://washdata.org",
  "WHO, Drinking-water fact sheet: https://www.who.int/news-room/fact-sheets/detail/drinking-water",
  "Python libraries: pandas, NumPy, Matplotlib, Seaborn, Plotly, kagglehub; Google Colaboratory.",
  "GitHub repository: " + REPO,
  "Colab notebook: " + COLAB)

# 20 thank you
set_text(S[19], "TextBox 3", "SDG 6 – Clean Water and Sanitation  •  BMSCE", bullet=False)

prs.save(OUT)
print("saved", OUT)
