import copy, re, sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

SRC = sys.argv[1]
OUT = sys.argv[2]
FIG = sys.argv[3]  # folder with fig*.png

TITLE = "SDG 6 – Clean Water & Sanitation: Global Water Quality and Waterborne Disease Analysis (2000–2024)"
TEAM = [("SHIVANSHU", "1WA24CS269"), ("SHRESHTHABA GOHIL", "1WA24CS274"),
        ("SHREYANSH AGRAWAL", "1WA24CS278"), ("SYED ASGAR", "1WA24CS308")]
GUIDE_UP = "Mrs. RACHNA M.S"
GUIDE = "Mrs. Rachna M.S"
COLAB = "https://colab.research.google.com/drive/1u3yaDCyDhLOVnEsstCd4MbtbMrJfMhqu?usp=sharing"
GITHUB = "https://github.com/rovsengine-ai/sdg-6-clean-water-and-sanitation"

d = docx.Document(SRC)
body = d.element.body

# ---------------------------------------------------------------- cover / certificate
def all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p

def set_text(p, text):
    runs = p.runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)

name_map = {"SUBARNO": 0, "SUCHITA": 1, "VIJAY": 2, "M AMARNATH": 3}
for p in list(all_paragraphs(d)):
    t = p.text.strip()
    if not t or not p.runs:
        continue
    if t.startswith("Decline of StackOverflow"):
        set_text(p, TITLE)
    elif "SNEHA" in t:
        lead = re.match(r"\s*", p.text).group(0)
        set_text(p, lead + GUIDE_UP)
    elif t.startswith("Dr. Sneha"):
        set_text(p, GUIDE)
    elif any(t.startswith(k) for k in name_map) and "certify" not in t:
        i = next(v for k, v in name_map.items() if t.startswith(k))
        set_text(p, f"{TEAM[i][0]}({TEAM[i][1]})")
    elif t.startswith("This is to certify"):
        runs = p.runs
        # rebuild: keep run formatting from template runs
        normal = copy.deepcopy(runs[0]._r)
        bold = copy.deepcopy(runs[2]._r)
        for r in runs:
            r._r.getparent().remove(r._r)
        names = " , ".join(f"{n}({u})" for n, u in TEAM)
        pieces = [("This is to certify that the project work entitled “", 0), (TITLE, 1),
                  (f"” carried out by {names} who are bonafide students of ", 0),
                  ("B. M. S. College of Engineering.", 1),
                  (" It is in partial fulfillment for the award of ", 0),
                  ("Bachelor of Engineering in Computer Science and Engineering", 1),
                  (" of the Visvesvaraya Technological University, Belgaum during the year 2026-27.  "
                   "The AAT report has been approved as it satisfies the academic requirements in respect of ", 0),
                  ("Data Exploration and Visualization (23CS5PCDEV) ", 1),
                  ("work prescribed for the said degree.", 0)]
        for txt, b in pieces:
            r = copy.deepcopy(bold if b else normal)
            for tnode in r.findall(qn("w:t")):
                r.remove(tnode)
            for lr in r.findall(qn("w:lastRenderedPageBreak")):
                r.remove(lr)
            tn = OxmlElement("w:t"); tn.set(qn("xml:space"), "preserve"); tn.text = txt
            r.append(tn)
            p._p.append(r)

# ---------------------------------------------------------------- prototypes
kids = list(body.iterchildren())
def find_p(prefix):
    for el in kids:
        if el.tag == qn("w:p") and "".join(el.itertext()).strip().startswith(prefix):
            return el
    raise KeyError(prefix)

abstract_el = find_p("1. Abstract")
proto = {
    "H1first": find_p("1. Abstract"),
    "H1": find_p("2. Introduction"),
    "H2": find_p("5.1 Dataset Sources"),
    "H3": find_p("8.2.1 ChatGPT"),
    "P": find_p("This project investigates"),
    "N": find_p("Construct and validate"),
    "B": find_p("Stack Exchange API v2.3 (Questions"),
    "L": find_p("Why this chart is selected: A scatter"),
    "PREP": find_p("Checking missing values"),
    "REF": find_p("Stack Exchange API v2.3: Official"),
    "CAP": find_p("Figure 8.2:"),
    "TCAP": find_p("Table 5.1"),
}
cap_idx = kids.index(proto["CAP"])
proto["IMG"] = kids[cap_idx - 1]
proto = {k: copy.deepcopy(v) for k, v in proto.items()}

# remove everything from Abstract to end (keep final sectPr)
start = kids.index(abstract_el)
final_sect = body.find(qn("w:sectPr"))
for el in kids[start:]:
    if el is not final_sect:
        body.remove(el)

def new_para(kind):
    el = copy.deepcopy(proto[kind])
    for child in list(el):
        if child.tag != qn("w:pPr"):
            el.remove(child)
    final_sect.addprevious(el)
    return el

BOLD_RPR = '<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:b/><w:bCs/></w:rPr>'

def add_runs(el, text, base_rpr=None, all_bold=False):
    parts = re.split(r"(\*\*.+?\*\*)", text)
    for part in parts:
        if not part:
            continue
        b = part.startswith("**") and part.endswith("**")
        if b:
            part = part[2:-2]
        r = OxmlElement("w:r")
        if base_rpr is not None:
            rp = copy.deepcopy(base_rpr)
            if (b or all_bold) and rp.find(qn("w:b")) is None:
                rp.insert(0, OxmlElement("w:b"))
            r.append(rp)
        elif b or all_bold:
            rp = OxmlElement("w:rPr"); rp.append(OxmlElement("w:b")); rp.append(OxmlElement("w:bCs")); r.append(rp)
        t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = part
        r.append(t)
        el.append(r)

def heading_rpr(kind):
    r = proto[kind].find(qn("w:r"))
    rp = r.find(qn("w:rPr")) if r is not None else None
    return copy.deepcopy(rp) if rp is not None else None

first_h1 = [True]
def H1(t):
    kind = "H1first" if first_h1[0] else "H1"
    first_h1[0] = False
    add_runs(new_para(kind), t, heading_rpr(kind))
def H2(t): add_runs(new_para("H2"), t, heading_rpr("H2"))
def H3(t): add_runs(new_para("H3"), t, heading_rpr("H3"))
def P(t): add_runs(new_para("P"), t)
def N(t): add_runs(new_para("N"), t)
def left_if_url(el, t):
    if "http" in t:
        jc = el.find(qn("w:pPr")).find(qn("w:jc"))
        if jc is not None:
            jc.set(qn("w:val"), "left")
def B(t):
    el = new_para("B"); left_if_url(el, t); add_runs(el, t)
def L(t): add_runs(new_para("L"), t)
def PREP(t): add_runs(new_para("PREP"), t)
def REF(t):
    el = new_para("REF"); left_if_url(el, t); add_runs(el, t)

fig_no = {}
def IMG(fname, caption, width=6.0):
    el = new_para("IMG")
    p = Paragraph(el, d._body)
    p.add_run().add_picture(f"{FIG}/{fname}", width=Inches(width))
    cap = new_para("CAP")
    add_runs(cap, caption, all_bold=True)

def CHART(why, pattern, meaning):
    L(f"**Why this chart is selected:** {why}")
    L(f"**Pattern observed:** {pattern}")
    L(f"**What the pattern indicates & conclusion:** {meaning}")

def TABLE(caption, rows, widths, font=10):
    add_runs(new_para("TCAP"), caption, all_bold=True)
    tbl = d.add_table(rows=len(rows), cols=len(rows[0]))
    tbl.style = d.styles["Table Grid"]
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    final_sect.addprevious(tbl._tbl)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.width = Inches(widths[j])
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_after = Pt(2)
            cp.paragraph_format.space_before = Pt(2)
            if j > 0 and i > 0 and re.fullmatch(r"[\d.,+\-–]+", str(val)):
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if i == 0:
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cp.add_run(str(val))
            r.font.size = Pt(font)
            r.font.name = "Times New Roman"
            if i == 0:
                r.bold = True
                tcPr = cell._tc.get_or_add_tcPr()
                shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "D9E2F3")
                tcPr.append(shd)
    # repeat header row
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
    sp = new_para("P")  # spacer after table

# ================================================================= CONTENT
H1("1. Abstract")
P("This project investigates the state of **clean water, sanitation and waterborne disease** across ten countries between 2000 and 2024, in direct support of **United Nations Sustainable Development Goal 6 (Clean Water and Sanitation)**. Unsafe drinking water and inadequate sanitation remain among the leading environmental causes of illness worldwide, driving diseases such as diarrhea, cholera and typhoid. Understanding how access to safe water, sanitation coverage, water quality and disease burden differ between countries and over time is essential for prioritising public investment and for tracking progress towards the 2030 agenda.")
P("To study this, we used the public Kaggle dataset **Water Pollution & Disease** (water_pollution_disease.csv, 3,000 records × 24 columns, MIT licence), which covers the USA, India, China, Brazil, Nigeria, Bangladesh, Mexico, Indonesia, Pakistan and Ethiopia across five regions per country and 25 years (2000–2024). The dataset combines water-source and treatment information, seven physico-chemical and microbial water-quality indicators (contaminant level, pH, turbidity, dissolved oxygen, nitrate, lead and bacteria count), SDG 6 access indicators (clean water access and sanitation coverage), health outcomes (diarrhea, cholera and typhoid cases per 100,000 people and infant mortality) and socio-economic and climate context. Using Python in **Google Colab** (NumPy, pandas, Matplotlib, Seaborn and Plotly), we built a single-pass data engineering pipeline that downloads the data with kagglehub, standardises column names, reshapes the three disease columns from wide to long format (9,000 disease observations), cleans and type-casts the records, and produces static and interactive visualizations: box, violin, stacked bar, line, donut, radar, heatmap and kernel density plots, together with Pearson correlation and a country summary table.")
P("The analysis shows that average clean water access across all records is **64.6%** and average sanitation coverage is **60.4%**, meaning that roughly one in three people represented in the data still lacks safe water. Country averages lie in a narrow band, from **Pakistan (63.4%)** to **China (66.5%)** for water access and from **Mexico (57.3%)** to **China (62.8%)** for sanitation, while the spread **within** each country is very wide (inter-quartile range of about 33–37 percentage points). **Diarrhea dominates the waterborne disease burden (77.3% of average cases)**, followed by typhoid (15.2%) and cholera (7.5%); Brazil carries the highest combined burden (337.3 cases per 100,000) and the USA the lowest (313.0). Correlation between clean water access and disease cases is very weak (|r| < 0.03).")
P("We conclude that the dataset clearly illustrates the structure of the SDG 6 problem — large gaps in water and sanitation coverage and a disease burden concentrated in diarrhea — but its near-uniform distributions and weak correlations indicate that it behaves like an **illustrative / simulated dataset** rather than official monitoring data. The pipeline and visualizations developed here can be reused directly on official WHO/UNICEF Joint Monitoring Programme (JMP) data to support evidence-based water and sanitation policy.")

H1("2. Introduction")
P("Access to safe drinking water and sanitation is a basic human right and a foundation for public health, education, gender equality and economic productivity. Yet, according to the WHO/UNICEF Joint Monitoring Programme, billions of people worldwide still lack safely managed drinking water and sanitation services, and contaminated water is a major transmission route for diarrheal diseases, cholera and typhoid. Children under five are particularly vulnerable, and repeated diarrheal infections contribute to malnutrition and infant mortality.")
P("The United Nations recognised this challenge through **Sustainable Development Goal 6 – Clean Water and Sanitation**, which aims to “ensure availability and sustainable management of water and sanitation for all” by 2030. Its targets include universal and equitable access to safe and affordable drinking water (Target 6.1), adequate and equitable sanitation and hygiene for all (Target 6.2), and improved water quality through reduced pollution and safe treatment of wastewater (Target 6.3). Progress on these targets is closely tied to **SDG 3 (Good Health and Well-being)**, in particular Target 3.3, which calls for ending epidemics of waterborne and other communicable diseases.")
P("This study explores water quality, access and disease outcomes across ten countries that together represent high-income, upper-middle-income and lower-middle-income economies — the USA, China, Brazil, Mexico, India, Indonesia, Bangladesh, Pakistan, Nigeria and Ethiopia — over a 25-year window from 2000 to 2024. It examines how clean water access and sanitation coverage are distributed within and across countries, how they changed over time, how the burden of diarrhea, cholera and typhoid is composed, and whether higher access to clean water is associated with fewer waterborne disease cases.")
P("Data exploration and visualization are essential for a problem of this kind. A single national average can hide very large differences between regions and years, and the relationships between water quality, access and disease are multi-dimensional. Distribution plots (box, violin and density plots), comparative charts (stacked bars and radar charts), trend lines and heatmaps make these patterns visible at a glance, allowing policy makers, students and researchers to identify where coverage gaps are largest and where interventions are most needed.")

H1("3. Problem Statement")
P("Despite decades of investment, unsafe water and poor sanitation continue to cause a large share of the global disease burden, and progress towards SDG 6 is uneven both between and within countries. Decision makers need a clear, data-driven picture of where access gaps exist, how they are changing over time and how they relate to waterborne disease, but raw records containing dozens of water-quality, access, health and socio-economic variables are difficult to interpret directly.")
P("The problem investigated in this study is to explore and visualize the relationship between water quality, access to clean water, sanitation coverage and waterborne disease across ten countries from 2000 to 2024 (3,000 records) by addressing four core dimensions:")
B("**Coverage gaps:** Measuring how clean water access and sanitation coverage vary between countries and, more importantly, within each country across regions and years.")
B("**Trends over time:** Determining whether clean water access and sanitation coverage show a clear improving trend over 2000–2024 and how country progress compares across five-year periods.")
B("**Disease burden:** Quantifying the average burden of diarrhea, cholera and typhoid per 100,000 people, identifying which disease dominates and which countries carry the highest combined burden.")
B("**Access–health relationship:** Evaluating whether populations with higher access to clean water experience fewer waterborne disease cases, and comparing selected countries on access, contamination, healthcare and disease indicators in a single view.")

H1("4. Objectives")
P("The primary goal of this data exploration and visualization study is to analyse global water quality, sanitation and waterborne disease patterns in support of SDG 6. Specifically, the project aims to achieve the following objectives:")
N("**Acquire and load a real public dataset:** Download the Kaggle Water Pollution & Disease dataset automatically using kagglehub (with a manual-upload fallback), and load all 3,000 records and 24 columns into pandas.")
N("**Clean and standardise the data:** Strip and shorten column names, preserve the treatment category “None” as a valid value, remove duplicates, coerce numeric types, fill any numeric gaps with the median and sort records chronologically.")
N("**Reshape wide data into long format:** Melt the three disease columns (Diarrhea, Cholera, Typhoid) into a single Disease/Cases layout so that diseases can be compared, grouped and plotted together.")
N("**Compare countries on clean water and sanitation:** Use box plots and violin plots to compare the median, spread and shape of clean water access and sanitation coverage across the ten countries.")
N("**Study trends over the years:** Plot yearly clean water access and sanitation coverage trends (3-year rolling averages) and a country × five-year-period heatmap to track progress from 2000 to 2024.")
N("**Quantify the waterborne disease burden:** Use a stacked bar chart and a donut chart to compare average diarrhea, cholera and typhoid cases per 100,000 people by country and overall.")
N("**Test the access–disease relationship:** Group records into 10-percentage-point bands of clean water access, plot average disease cases per band and compute Pearson correlation coefficients.")
N("**Compare selected countries on multiple indicators:** Build a normalised (0–100) radar chart comparing India, Nigeria, Bangladesh and the USA on access, sanitation, healthcare, contamination, bacteria and diarrhea.")
N("**Summarise key insights for SDG 6:** Produce a country-level summary table and highlight the lowest and highest performers to support policy prioritisation.")

H1("5. Dataset Description and Data Acquisition")
H2("5.1 Dataset Sources and Acquisition Links")
P("This study uses the public **Water Pollution & Disease** dataset published on Kaggle. The dataset was downloaded programmatically inside the notebook using the kagglehub library (no API key required), and the notebook also supports manual upload of the CSV file to the Colab /content directory.")
B("**Kaggle – Water Pollution and Disease:** https://www.kaggle.com/datasets/khushikyad001/water-pollution-and-disease (file: water_pollution_disease.csv, MIT licence)")
B("**Project Notebook (Google Colab):** " + COLAB)
B("**GitHub Repository (all project code):** " + GITHUB)
B("**Project Dataset Files:** water_pollution_disease.csv and the companion workbook SDG6_Water_Pollution_Disease_Dataset.xlsx (sheets: About, Raw_Data, Data_Dictionary, Country_Summary, Yearly_Trend, Water_Source_Summary and Disease_Long)")
H2("5.2 Reasons for Selecting the Dataset")
P("The dataset was selected because it brings together, in a single table, every dimension needed to study SDG 6: where water comes from and how it is treated, how clean it is, how many people have access to safe water and sanitation, and what the resulting health outcomes are. It covers ten populous countries with very different income levels and climates, five regions per country and a 25-year period, which allows cross-country, within-country and over-time comparisons. Its mix of categorical, continuous and count variables also makes it well suited to demonstrating a wide range of exploratory visualization techniques, and its open MIT licence allows free academic use.")
H2("5.3 Dataset Dimensions and Time Period Covered")
B("**Wide dataset (water_pollution_disease.csv):** 3,000 rows and 24 columns, with no missing values and no duplicate records.")
B("**Long dataset (derived):** 9,000 rows and 9 columns, created by melting the three disease columns into Disease/Cases pairs (3,000 records × 3 diseases).")
B("**Countries (10):** USA (319 records), Nigeria (315), China (311), Indonesia (304), Pakistan (298), Ethiopia (293), Brazil (291), Bangladesh (291), India (290) and Mexico (288).")
B("**Regions (5 per country):** East (625), Central (611), West (594), North (590) and South (580).")
B("**Time period:** 2000 to 2024 (25 years), with 101–142 records per year and on average 12 records per country-year.")
H2("5.4 Data Dictionary and Feature Types")
P("The table below summarises the 24 attributes of the dataset, grouped by theme, together with their data types and units.")
TABLE("Table 5.1: Water Pollution & Disease Dataset (water_pollution_disease.csv) Attributes", [
    ["Group", "Attribute", "Type", "Unit / Values"],
    ["Location & time", "Country", "Categorical", "10 countries"],
    ["", "Region", "Categorical", "North, South, East, West, Central"],
    ["", "Year", "Integer", "2000 – 2024"],
    ["Water source & treatment", "Water Source Type", "Categorical", "River, Spring, Tap, Well, Lake, Pond"],
    ["", "Water Treatment Method", "Categorical", "Boiling, Chlorination, Filtration, None"],
    ["Water quality", "Contaminant Level", "Float", "ppm (0 – 10)"],
    ["", "pH Level", "Float", "6.0 – 8.5"],
    ["", "Turbidity", "Float", "NTU (0 – 5)"],
    ["", "Dissolved Oxygen", "Float", "mg/L (3 – 10)"],
    ["", "Nitrate Level", "Float", "mg/L (0.05 – 50)"],
    ["", "Lead Concentration", "Float", "µg/L (0 – 20)"],
    ["", "Bacteria Count", "Integer", "CFU/mL (0 – 4,998)"],
    ["SDG 6 access", "Access to Clean Water", "Float", "% of population (30 – 100)"],
    ["", "Sanitation Coverage", "Float", "% of population (20 – 100)"],
    ["Health outcomes", "Diarrheal Cases", "Integer", "per 100,000 people"],
    ["", "Cholera Cases", "Integer", "per 100,000 people"],
    ["", "Typhoid Cases", "Integer", "per 100,000 people"],
    ["", "Infant Mortality Rate", "Float", "per 1,000 live births"],
    ["Socio-economic & climate", "GDP per Capita", "Integer", "USD"],
    ["", "Healthcare Access Index", "Float", "0 – 100"],
    ["", "Urbanization Rate", "Float", "%"],
    ["", "Rainfall", "Integer", "mm per year"],
    ["", "Temperature", "Float", "°C"],
    ["", "Population Density", "Integer", "people per km²"],
], [1.6, 1.9, 1.0, 2.0])
H2("5.5 Data Collection Methodology, Limitations, and Reliability")
P("**Collection methodology:** The dataset was obtained directly from Kaggle using kagglehub.dataset_download(), which caches the files locally; the notebook then copies the CSV into the working directory. If the download is unavailable, the notebook prompts the user to upload the CSV manually, and as a last resort it can generate a dataset with the same 24-column schema so that every step remains runnable.")
P("**Reliability and limitations:** The dataset is a compiled, record-level table rather than an official national statistic, and its records are not aggregated to one value per country-year. Exploratory checks show near-uniform distributions for most variables, very similar country averages and near-zero correlations between variables — characteristics typical of illustrative or synthetic data. The results in this report are therefore interpreted as a demonstration of the analytical and visualization pipeline and of the structure of the SDG 6 problem, and should be validated against official WHO/UNICEF JMP and WHO Global Health Observatory data before being used for policy decisions.")

H1("6. Tools and Technologies Used")
H2("6.1 Execution Environment and Data Sources")
P("This project was executed in **Google Colab**, a cloud-based Jupyter notebook environment that provides a ready-to-use Python runtime with all major data science libraries pre-installed, requiring no local setup. The notebook installs any missing helper packages (pypdf and kagglehub) automatically, downloads the dataset from Kaggle, and runs the complete pipeline — loading, reshaping, cleaning, visualization and summary — in sequential, clearly labelled steps.")
H2("6.2 Core Data Manipulation Libraries")
P("The analytical pipeline relies on standard Python data science packages:")
B("**pandas (pd):** Used to read the CSV (with keep_default_na=False so that the treatment category “None” is not misread as missing), rename columns, melt wide data into long format (melt), remove duplicates, fill missing numeric values with the median, group and aggregate data by country, year, period and access band (groupby, pivot_table), bin continuous values (pd.cut) and compute descriptive statistics (describe) and Pearson correlations (corr).")
B("**NumPy (np):** Used for numerical arrays, bin edges for the clean water access bands (np.arange), year tick positions and min–max normalisation of radar-chart indicators.")
B("**kagglehub, os, glob and shutil:** Used to download the public Kaggle dataset, locate the CSV file and copy it into the Colab workspace.")
B("**pypdf:** Used in the optional steps to extract and keyword-search text from the project presentation PDF.")
H2("6.3 Static Visualization Libraries")
B("**Matplotlib (plt):** Used as the base plotting engine, with a customised professional theme (slate axis colours, light grid lines and consistent title and label sizes), multi-panel layouts (subplots) and fine control over titles, labels and ticks.")
B("**Seaborn (sns):** Used for statistical plots built on Matplotlib, including box plots with mean markers, line plots with rolling averages, annotated heatmaps, kernel density estimate (KDE) plots and violin plots with quartile lines, together with a consistent tab10 country palette.")
H2("6.4 Interactive Visualization Libraries")
B("**Plotly Express and Plotly Graph Objects (px, go):** Used to build interactive charts with hover tooltips — the stacked bar chart of disease burden by country, the donut chart of disease composition and the dark-themed radar chart comparing countries — allowing users to inspect exact values directly in the notebook.")

H1("7. Data Preprocessing and Preparation")
H2("7.1 Overview of Preprocessing Steps")
P("Before running the visualizations, the dataset was audited and prepared in Steps 3–5 of the notebook to ensure consistent column names, correct data types and a clean structure for both wide and long analysis.")
PREP("**Loading and standardising column names:** The CSV was loaded into pandas (3,000 rows × 24 columns, plus a source label), column names were stripped of extra spaces, and long names were shortened for presentation — for example “Access to Clean Water (% of Population)” became Clean Water Access (%), and “Diarrheal Cases per 100,000 people” became Diarrhea.")
PREP("**Preserving valid categories:** The water treatment method “None” is a genuine category (747 records with no treatment). The file was therefore read with keep_default_na=False and na_values=[\"\"] so that pandas does not convert “None” into a missing value.")
PREP("**Checking missing values:** After loading, the wide dataset contains 0 missing values across all 24 columns. As a safeguard, any missing numeric values would be filled with the column median, and rows without Country or Year would be dropped.")
PREP("**Removing duplicate records:** drop_duplicates() confirmed 0 duplicate records, so all 3,000 observations were retained.")
PREP("**Correcting data types and ordering:** Year was cast to integer, disease Cases were converted with pd.to_numeric(errors=\"coerce\"), and both tables were sorted by Year and Country so that trend charts are plotted in chronological order.")
PREP("**Range validation:** Summary statistics (Table 7.1) confirm that every variable lies within a physically valid range — pH between 6.0 and 8.5, access and coverage between 20% and 100%, and non-negative disease counts — so no invalid values had to be removed.")
H2("7.2 Data Reshaping and Feature Engineering")
P("Several derived structures were created on top of the cleaned table to support specific visualizations:")
B("**Wide-to-long reshaping:** The three disease columns were melted into a long table with Disease and Cases columns (9,000 rows × 9 columns), keeping Country, Region, Year, Water Source Type, Water Treatment Method, Clean Water Access (%) and Sanitation Coverage (%) as identifiers.")
B("**3-year rolling averages:** Yearly country means of clean water access and sanitation coverage were smoothed with a 3-year rolling mean per country to make long-term direction easier to read.")
B("**Five-year periods:** Years were grouped into 2000–04, 2005–09, 2010–14, 2015–19 and 2020–24 using pd.cut for the country progress heatmap.")
B("**Clean water access bands:** Clean Water Access (%) was binned into 10-percentage-point bands (30–40% to 90–100%) to compare average disease cases at different access levels.")
B("**Min–max normalisation:** Country averages of six indicators were rescaled to 0–100 so that variables with different units can be compared on one radar chart.")
TABLE("Table 7.1: Descriptive Summary of Key Numeric Variables (n = 3,000)", [
    ["Variable", "Mean", "Std", "Min", "Median", "Max"],
    ["Clean Water Access (%)", "64.61", "20.31", "30.01", "64.78", "99.99"],
    ["Sanitation Coverage (%)", "60.37", "23.16", "20.01", "60.58", "99.99"],
    ["Contaminant Level (ppm)", "4.95", "2.86", "0.00", "4.95", "10.00"],
    ["pH Level", "7.26", "0.72", "6.00", "7.28", "8.50"],
    ["Turbidity (NTU)", "2.48", "1.42", "0.00", "2.46", "4.99"],
    ["Nitrate Level (mg/L)", "25.08", "14.51", "0.05", "24.79", "49.99"],
    ["Lead Concentration (µg/L)", "10.05", "5.80", "0.00", "10.07", "20.00"],
    ["Bacteria Count (CFU/mL)", "2488.48", "1431.42", "0", "2469", "4998"],
    ["Diarrhea (per 100k)", "249.78", "144.11", "0", "248", "499"],
    ["Cholera (per 100k)", "24.25", "14.33", "0", "24", "49"],
    ["Typhoid (per 100k)", "49.27", "28.98", "0", "49", "99"],
    ["Infant Mortality (per 1,000)", "50.81", "28.47", "2.06", "50.23", "99.99"],
    ["Healthcare Access Index", "50.03", "28.90", "0.19", "50.39", "99.98"],
], [2.3, 0.85, 0.85, 0.75, 0.85, 0.75])

H1("8. Exploratory Data Analysis (EDA), Data Visualization and Interpretation")
P("This chapter presents the exploratory data analysis carried out in the project notebook across univariate, bivariate, multivariate and time-trend dimensions. Every visualization is accompanied by its figure title, the reason it was selected, the pattern observed and what the pattern indicates.")

H2("8.1 Univariate Analysis")
P("Univariate exploration examines the distribution of each waterborne disease and the overall composition of the disease burden.")
H3("8.1.1 Probability Density of Waterborne Disease Cases")
IMG("fig07b.png", "Figure 8.1: Waterborne Disease Case Probability Density Distributions (KDE)")
CHART("A kernel density estimate (KDE) plot shows the full shape of a continuous distribution — its centre, spread, skewness and any multiple peaks — and allows the three diseases to be overlaid on one axis using the long-format table.",
      "As shown in **Figure 8.1**, the three diseases occupy very different ranges. Cholera is concentrated between 0 and 49 cases per 100,000 (mean **24.3**), typhoid between 0 and 99 (mean **49.3**), and diarrhea is spread almost evenly between 0 and 499 (mean **249.8**, standard deviation 144.1). All three distributions are flat-topped with near-zero skewness (diarrhea 0.012, cholera −0.011, typhoid 0.016), and their means and medians are almost identical.",
      "Diarrhea has both the highest typical level and by far the greatest variability, so it drives the overall disease burden. The flat, rectangular shapes indicate approximately uniform distributions, which is a sign that the dataset is illustrative rather than drawn from real surveillance data, where disease counts are usually right-skewed.")
H3("8.1.2 Waterborne Disease Composition")
IMG("fig04.png", "Figure 8.2: Waterborne Disease Composition – 10 Countries", 5.3)
CHART("A donut chart is an effective way to show the share of each category in a whole; the central label keeps the focus on waterborne diseases, and the interactive Plotly version shows exact averages on hover.",
      "**Figure 8.2** shows that **diarrhea accounts for 77.3%** of average waterborne disease cases, **typhoid for 15.2%** and **cholera for 7.5%**.",
      "More than three-quarters of the waterborne disease burden comes from diarrheal disease. Interventions that reduce faecal contamination of drinking water — safe water storage, household treatment, sanitation and hand-washing — would therefore address the largest share of the burden.")

H2("8.2 Bivariate Analysis")
P("Bivariate analysis investigates pairwise relationships between country and SDG 6 access indicators, and between clean water access and disease cases.")
H3("8.2.1 Country vs. Access to Clean Water")
IMG("fig01.png", "Figure 8.3: Access to Clean Water – Range & Distribution by Country (2000–2024)")
CHART("Box plots summarise the median, inter-quartile range and full range of a continuous variable for each category, and white mean markers show where the average lies. Ordering countries by median makes the ranking easy to read.",
      "In **Figure 8.3**, median clean water access ranges from **61.7% (Pakistan)** and 61.9% (Nigeria) to **67.4% (China)** and 66.5% (Indonesia). Every country spans almost the full range from about 30% to 100%, with inter-quartile ranges between **33.2 points (India)** and **36.7 points (Nigeria)**.",
      "Differences between countries are small compared with the very large differences within each country. This means that national averages hide many regions and years with low access, so SDG 6 Target 6.1 cannot be tracked using a single national figure — sub-national monitoring is needed.")
H3("8.2.2 Country vs. Sanitation Coverage")
IMG("fig07c.png", "Figure 8.4: Sanitation Coverage Violin Distributions & Density Profiles by Country")
CHART("Violin plots combine a box plot with a mirrored density curve, revealing not only the quartiles (dashed lines) but also where values are concentrated.",
      "**Figure 8.4** shows that median sanitation coverage is lowest in **Mexico (54.3%)** and the USA (56.4%) and highest in **China (64.5%)** and Brazil (64.3%). The violins are broad and nearly rectangular for every country, covering roughly 20% to 100%.",
      "Sanitation coverage (average 60.4%) is lower than clean water access (64.6%), confirming that sanitation lags behind water supply — a pattern also seen in global JMP reporting. The wide, uniform spread again highlights large within-country inequality relevant to SDG Target 6.2.")
H3("8.2.3 Clean Water Access Level vs. Waterborne Disease Cases")
IMG("fig06.png", "Figure 8.5: Waterborne Disease Cases by Clean Water Access Level")
CHART("Grouping records into 10-percentage-point access bands and plotting the average cases per band shows whether disease cases fall as access improves; Pearson correlation quantifies the strength of the linear relationship.",
      "**Figure 8.5** shows almost flat lines. Average diarrhea cases vary only between **242.8 (30–40% access)** and **260.3 (60–70% access)** per 100,000, while cholera (23.7–25.0) and typhoid (48.1–49.9) are nearly constant. Pearson correlations between clean water access and disease are **r = +0.009 (diarrhea)**, **+0.023 (cholera)** and **−0.015 (typhoid)**.",
      "In this dataset there is no meaningful linear relationship between clean water access and waterborne disease. This contradicts well-established real-world evidence that improved water and sanitation sharply reduce diarrheal disease, and is a key reason we treat the dataset as illustrative. In real JMP and WHO data, a strong negative relationship would be expected.")

H2("8.3 Multivariate Analysis")
P("Multivariate analysis compares several indicators at once across countries, combining disease types, access, contamination and healthcare in single views.")
H3("8.3.1 Waterborne Disease Burden Across Countries")
IMG("fig02.png", "Figure 8.6: Waterborne Disease Burden Across Countries (Stacked Bar)")
CHART("A stacked bar chart shows both the total burden for each country and the contribution of each disease, with countries sorted from highest to lowest total. Labels inside each segment give the exact average.",
      "**Figure 8.6** shows that **Brazil (337.3)** and **Mexico (331.7)** have the highest combined average burden per 100,000 people, followed by India (326.0) and Pakistan (324.3), while **the USA (313.0)** and China (314.9) have the lowest. In every country diarrhea forms the largest segment (240–261 cases), with typhoid (47–53) and cholera (23–25) much smaller.",
      "The total burden differs by only about 24 cases per 100,000 between the highest and lowest country, and the composition is almost identical everywhere. Diarrheal disease is the dominant waterborne health risk in all ten countries.")
H3("8.3.2 Multi-Indicator Radar Comparison of Selected Countries")
IMG("fig05.png", "Figure 8.7: SDG 6 Country Comparison – Water, Sanitation & Health (India, Nigeria, Bangladesh, USA)", 5.3)
CHART("A radar chart places six indicators with different units — clean water access, sanitation coverage, healthcare access index, contaminant level, bacteria count and diarrhea cases — on a common 0–100 scale (min–max normalised across all ten countries), so that each country appears as a shape that can be compared at a glance.",
      "In **Figure 8.7**, **India** scores highest on clean water access (65.45%, normalised 65) but also has the highest diarrhea level among the four (254.1 cases, normalised 66). **Nigeria** has the best healthcare access index (normalised 100) but the lowest clean water access (normalised 5). **Bangladesh** has the highest sanitation coverage (61.8%, normalised 83) and the highest contaminant level (5.18 ppm, normalised 100). **The USA** has the lowest diarrhea level (240.0 cases, normalised 0).",
      "Each country has a different profile of strengths and weaknesses, so a single policy cannot fit all: Nigeria would benefit most from expanding water access, Bangladesh from reducing contamination, and India from converting good access into lower disease through treatment and hygiene. Because normalisation stretches small absolute differences to the full 0–100 scale, the chart should be read together with the actual values shown in the hover labels.")
H3("8.3.3 SDG 6 Country Summary Table")
P("Step 15 of the notebook aggregates the main SDG 6 indicators by country into a single summary table, sorted by clean water access.")
TABLE("Table 8.1: Key Insights – SDG 6 Country Summary (averages, 2000–2024)", [
    ["Country", "Clean Water (%)", "Sanitation (%)", "Contaminant (ppm)", "Diarrhea", "Cholera", "Typhoid", "Infant Mort."],
    ["Pakistan", "63.39", "60.79", "4.65", "250.19", "24.52", "49.59", "49.70"],
    ["Nigeria", "63.54", "60.44", "5.14", "246.93", "24.22", "47.79", "53.45"],
    ["Ethiopia", "63.57", "60.30", "4.98", "248.88", "24.75", "48.39", "51.19"],
    ["USA", "63.97", "58.95", "4.99", "239.97", "24.72", "48.29", "49.65"],
    ["Brazil", "64.16", "61.50", "4.68", "261.34", "22.56", "53.36", "47.80"],
    ["Bangladesh", "64.40", "61.79", "5.18", "248.57", "23.99", "51.66", "52.88"],
    ["Mexico", "65.43", "57.26", "5.17", "260.17", "23.65", "47.85", "49.87"],
    ["India", "65.45", "59.72", "5.14", "254.14", "25.02", "46.82", "51.53"],
    ["Indonesia", "65.70", "60.15", "4.65", "248.18", "23.96", "50.59", "51.06"],
    ["China", "66.53", "62.75", "4.97", "241.36", "25.03", "48.55", "50.88"],
], [0.95, 0.85, 0.85, 0.9, 0.75, 0.7, 0.7, 0.8], font=9)
CHART("A summary table gives exact values for every country and indicator, complementing the charts and allowing direct ranking.",
      "**Table 8.1** shows that **Pakistan has the lowest clean water access (63.4%)** and **China the highest (66.5%)**; **Mexico has the lowest sanitation coverage (57.3%)**; **Brazil has the highest combined disease burden (337.3 cases per 100,000)**; Nigeria has the highest infant mortality (53.45 per 1,000); and **River** is the most common water source (538 records).",
      "The table condenses the analysis into a clear priority list for SDG 6: improving water access in Pakistan, Nigeria and Ethiopia, sanitation in Mexico and the USA, and disease prevention in Brazil and Mexico.")

H2("8.4 Time-Trend Analysis")
P("Time-trend analysis examines how clean water access and sanitation coverage changed between 2000 and 2024, both year by year and across five-year periods.")
H3("8.4.1 Yearly Clean Water Access and Sanitation Trends")
IMG("fig03.png", "Figure 8.8: Yearly Clean Water Access and Sanitation Coverage Trends (3-Year Rolling Average)")
CHART("Line charts are the standard way to display change over time. Using a 3-year rolling average per country removes year-to-year noise, and placing water access and sanitation side by side on a shared y-axis allows direct comparison.",
      "**Figure 8.8** shows that the country lines fluctuate within a band of roughly 55–72% for clean water access and 50–75% for sanitation, crossing each other repeatedly with no consistent upward slope. Across all countries, yearly average clean water access ranges from **59.8% (2004)** to **67.1% (2003)**, and sanitation from **56.5% (2010)** to **64.9% (2024)**.",
      "The data do not show the steady improvement in access that SDG 6 aims for; instead, values fluctuate around a stable mean. In real-world JMP data most of these countries show clear upward trends since 2000, so the absence of a trend here again reflects the illustrative nature of the dataset rather than an actual lack of progress.")
H3("8.4.2 Country Progress Heatmap over Five-Year Periods")
IMG("fig07a.png", "Figure 8.9: Clean Water Access Heatmap – Country Progress over 5-Year Periods")
CHART("An annotated heatmap displays a country × period matrix of average clean water access, using colour intensity to reveal high and low cells and exact values for precise reading.",
      "**Figure 8.9** shows period averages ranging from **58.6% (India, 2010–14)** to **70.3% (USA, 2010–14)**. Some countries show improvement in the latest period — Mexico rises from 60.2% (2000–04) to **69.5% (2020–24)** and Pakistan from 60.2% to **69.1%** — while others decline, such as the USA from 70.3% (2010–14) to 61.0% (2020–24) and India from 69.6% (2000–04) to 58.6% (2010–14) before recovering to 67.4%.",
      "Country progress is uneven and non-monotonic, with no country improving steadily across all five periods. The heatmap is useful for spotting periods of regression that would require investigation and corrective investment under SDG Target 6.1.")

H1("9. SDG (Sustainable Development Goal) Report")
H2("9.1 Alignment with United Nations Sustainable Development Goals")
P("This project's exploration of water quality, water and sanitation access and waterborne disease across ten countries connects directly to **SDG 6 (Clean Water and Sanitation)** as the primary goal, and to **SDG 3 (Good Health and Well-being)** and **SDG 10 (Reduced Inequalities)** as secondary goals.")
H2("9.2 Primary Goal Addressed: SDG 6 – Clean Water and Sanitation")
P("SDG 6 aims to ensure availability and sustainable management of water and sanitation for all by 2030. Our analysis contributes evidence for three of its targets:")
B("**Target 6.1 – Safe and affordable drinking water for all:** Clean Water Access (%) averages only **64.6%** across all records, with country medians between 61.7% and 67.4% and individual records as low as 30%. Box plots, the heatmap and the yearly trend lines show where and when access gaps are largest.")
B("**Target 6.2 – Adequate sanitation and hygiene for all:** Sanitation coverage averages **60.4%**, lower than water access in every country, with Mexico (57.3%) and the USA (59.0%) lowest on average. The violin plots reveal wide within-country inequality.")
B("**Target 6.3 – Improve water quality and reduce pollution:** The dataset tracks seven water-quality indicators; average contaminant level is 4.95 ppm, lead 10.05 µg/L (at the WHO guideline value of 10 µg/L), nitrate 25.1 mg/L and bacteria count 2,488 CFU/mL, and 747 records (24.9%) report no water treatment at all. The radar chart highlights Bangladesh as having the highest contamination among the compared countries.")
H2("9.3 Secondary Goals Addressed: SDG 3 and SDG 10")
P("Beyond water and sanitation, the findings carry clear implications for health and equity:")
B("**SDG 3 – Good Health and Well-being (Target 3.3: End epidemics of waterborne diseases; Target 3.2: End preventable deaths of newborns and children):** Diarrhea makes up 77.3% of average waterborne disease cases, with cholera and typhoid making up the rest, and average infant mortality is 50.8 per 1,000 live births. Prioritising diarrheal disease prevention through safe water, sanitation and hygiene would address the largest share of this burden.")
B("**SDG 10 – Reduced Inequalities (Target 10.2: Promote inclusion of all):** The very wide spread of water access and sanitation within every country — inter-quartile ranges of over 33 percentage points — shows that national averages hide large gaps between regions and communities. Visualizing distributions rather than single averages helps ensure that disadvantaged regions are not left behind.")

H1("10. Conclusion")
H2("10.1 Key Trends, Relationships, and Anomalies")
P("Across 3,000 records from ten countries between 2000 and 2024, the analysis produced the following key findings:")
B("**Large coverage gaps:** On average only **64.6%** of the population has access to clean water and **60.4%** has sanitation coverage, so roughly a third of people lack safe water and two-fifths lack adequate sanitation.")
B("**Small differences between countries, large differences within them:** Country averages differ by only about 3 percentage points for water access (Pakistan 63.4% to China 66.5%) and about 5.5 points for sanitation (Mexico 57.3% to China 62.8%), while within-country inter-quartile ranges exceed 33 points.")
B("**Diarrhea dominates the disease burden:** Diarrhea accounts for **77.3%** of average waterborne disease cases, typhoid 15.2% and cholera 7.5%. Brazil (337.3) and Mexico (331.7) have the highest combined burden and the USA (313.0) the lowest.")
B("**No clear time trend:** Yearly averages fluctuate (water access 59.8%–67.1%, sanitation 56.5%–64.9%) without a consistent upward slope, and country progress across five-year periods is uneven.")
B("**Anomaly – no access–disease relationship:** Correlations between clean water access and diarrhea, cholera and typhoid are all below |0.03|, and disease cases stay flat across access bands. Together with uniform distributions, this indicates that the dataset is illustrative/simulated rather than real surveillance data.")
H2("10.2 Learnings and Real-World Implications")
B("**End-to-end data pipeline:** We learned to build a reproducible pipeline in Google Colab — automatic Kaggle download, column standardisation, wide-to-long reshaping, cleaning, visualization and summary — that can be re-run on new data with minimal changes.")
B("**Choosing the right chart:** Box and violin plots expose within-group spread that averages hide; stacked bars and donuts show composition; radar charts compare multiple indicators; heatmaps and rolling-average lines reveal change over time.")
B("**Critical evaluation of data:** Exploration revealed that the dataset does not reproduce the well-known link between water access and disease, teaching us to question data quality and to validate findings against trusted sources before drawing policy conclusions.")
B("**Policy relevance:** Even with illustrative data, the analysis shows how SDG 6 monitoring should focus on sub-national gaps, on sanitation alongside water supply, and on diarrheal disease as the main health outcome.")
H2("10.3 Limitations")
B("**Illustrative dataset:** Near-uniform distributions, almost identical country averages and near-zero correlations suggest the Kaggle dataset is synthetic or randomly generated, so results describe the dataset rather than actual country conditions.")
B("**Record-level, unaggregated data:** Records are not one value per country-year, and the number of records per country-year varies (3–22), which limits formal time-series analysis.")
B("**Correlation is not causation:** Even with real data, associations between access and disease are affected by confounders such as healthcare, income, climate and reporting quality.")
H2("10.4 Future Scope")
B("**Official data:** Apply the same pipeline to WHO/UNICEF JMP water and sanitation estimates and WHO Global Health Observatory disease data for the same ten countries.")
B("**Statistical modelling:** Add regression or machine-learning models to estimate the effect of water access, sanitation, treatment and water quality on disease, controlling for GDP and healthcare access.")
B("**Geospatial and interactive dashboards:** Build choropleth maps and an interactive dashboard (e.g., Plotly Dash or Streamlit) so that policy makers can filter by country, region and year.")

H1("11. References")
REF("**Kaggle – Water Pollution and Disease dataset:** khushikyad001, water_pollution_disease.csv, MIT licence. https://www.kaggle.com/datasets/khushikyad001/water-pollution-and-disease")
REF("**United Nations – Sustainable Development Goal 6: Clean Water and Sanitation:** Goal and targets 6.1–6.3. https://sdgs.un.org/goals/goal6")
REF("**WHO/UNICEF Joint Monitoring Programme (JMP) for Water Supply, Sanitation and Hygiene:** https://washdata.org/")
REF("**World Health Organization – Drinking-water fact sheet and Guidelines for Drinking-water Quality:** https://www.who.int/news-room/fact-sheets/detail/drinking-water")
REF("**Python libraries:** pandas (https://pandas.pydata.org), NumPy (https://numpy.org), Matplotlib (https://matplotlib.org), Seaborn (https://seaborn.pydata.org), Plotly (https://plotly.com/python), kagglehub (https://github.com/Kaggle/kagglehub)")
REF("**Project Notebook and Dataset:** DEV_AAT.ipynb and water_pollution_disease.csv")
REF("**GitHub Repository:** All project code, notebook and dataset. " + GITHUB)
P("**Google Colab Link:**")
el = new_para("P"); left_if_url(el, COLAB); add_runs(el, COLAB)
P("**GitHub Repository Link:**")
el = new_para("P"); left_if_url(el, GITHUB); add_runs(el, GITHUB)

# table of contents page numbers
PAGES = {"Abstract": 1, "Introduction": 3, "Problem Statement": 4, "Objectives": 5,
         "Dataset Description and Data Acquisition": 7, "Tools and Technologies Used": 10,
         "Data Preprocessing and Preparation": 12, "Exploratory": 14, "SDG": 24,
         "Conclusion": 26, "References": 28}
for t in d.tables:
    if t.rows[0].cells[0].text.strip().startswith("Sl. No"):
        for row in t.rows[1:]:
            topic = row.cells[1].text.strip()
            key = next(k for k in PAGES if topic.startswith(k))
            set_text(row.cells[2].paragraphs[0], str(PAGES[key]))

d.save(OUT)
print("saved", OUT)
