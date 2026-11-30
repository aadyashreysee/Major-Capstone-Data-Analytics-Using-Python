# ================================================================
# DAP MAJOR CAPSTONE - NXP ACADEMIC CASE DATASET
# Google Colab Python analysis script
# Covers all FOUR business problems listed in the supplied workbook.
# IMPORTANT: The workbook says this sample data must not be published.
# Do not upload the raw/cleaned dataset or database to GitHub without
# explicit written permission from your faculty.
# ================================================================

# --------------------------- SECTION 0 ---------------------------
# Install/import libraries
# In Google Colab, run this cell first.

!pip -q install openpyxl statsmodels scikit-learn seaborn

import os
import re
import sqlite3
import warnings
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import statsmodels.formula.api as smf
from matplotlib.animation import FuncAnimation
from IPython.display import HTML

from google.colab import files
from IPython.display import display
from sklearn.preprocessing import StandardScaler
from sklearn.decomposition import PCA
from sklearn.impute import SimpleImputer

warnings.filterwarnings("ignore")
pd.set_option("display.max_columns", 50)
pd.set_option("display.width", 160)
sns.set_style("whitegrid")

OUTPUT_DIR = "/content/dap_capstone_outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# --------------------------- SECTION 1 ---------------------------
# Upload and read the faculty-provided Excel workbook

uploaded = files.upload()
excel_files = [name for name in uploaded.keys() if name.lower().endswith((".xlsx", ".xls"))]
if not excel_files:
    raise ValueError("Please upload the faculty-provided Excel workbook (.xlsx).")

EXCEL_PATH = excel_files[0]
print("Workbook selected:", EXCEL_PATH)

# Read only the Raw Data sheet for analysis.
raw = pd.read_excel(EXCEL_PATH, sheet_name="Raw Data")
print("Original dataset shape:", raw.shape)
display(raw.head())

# --------------------------- SECTION 2 ---------------------------
# Initial inspection and variable classification

print("\nDATASET DIMENSIONS")
print("Rows:", raw.shape[0], "| Columns:", raw.shape[1])

print("\nCOLUMN NAMES")
print(raw.columns.tolist())

print("\nDATA TYPES")
print(raw.dtypes)

print("\nDATASET INFORMATION")
raw.info()

print("\nMISSING VALUES BY COLUMN")
display(raw.isna().sum().to_frame("Missing_Count"))

print("\nEXACT DUPLICATE ROWS:", raw.duplicated().sum())
print("DUPLICATE ORDER IDs:", raw["Order_ID"].duplicated().sum())

numeric_cols = [
    "Order_Quantity_K", "Unit_Price_USD", "Discount_Pct",
    "Order_Value_USD_K", "Gross_Margin_Pct",
    "Promised_Lead_Time_Days", "Lead_Time_Days",
    "Defect_PPM", "Customer_Satisfaction_Score"
]
category_cols = [
    "Region", "Country", "Customer_Type", "End_Market",
    "Product_Family", "Manufacturing_Site", "Sales_Channel",
    "Contract_Type", "On_Time_Delivery"
]

print("\nNUMERICAL VARIABLES:", numeric_cols)
print("CATEGORICAL VARIABLES:", category_cols)
print("DATE VARIABLE: Order_Date")
print("IDENTIFIER VARIABLE: Order_ID")

# --------------------------- SECTION 3 ---------------------------
# Data cleaning: keep a copy of the raw data and document decisions

clean = raw.copy()
cleaning_log = []

# 3.1 Remove exact duplicate records.
exact_duplicates = int(clean.duplicated().sum())
clean = clean.drop_duplicates().copy()
cleaning_log.append({"Step": "Exact duplicate rows", "Records_Affected": exact_duplicates,
                     "Action": "Removed exact duplicate rows; retained first occurrence."})

# 3.2 Ensure Order_ID uniqueness after exact duplicate removal.
duplicate_ids = int(clean["Order_ID"].duplicated().sum())
if duplicate_ids > 0:
    clean = clean.drop_duplicates(subset=["Order_ID"], keep="first").copy()
cleaning_log.append({"Step": "Duplicate Order_ID", "Records_Affected": duplicate_ids,
                     "Action": "Retained first row for each Order_ID after checking duplicate records."})

# 3.3 Standardise whitespace and category labels.
for col in category_cols:
    clean[col] = clean[col].astype("string").str.strip()

# Specific mapping dictionaries are based on the data dictionary and observed variants.
category_maps = {
    "Region": {
        "gc": "Greater China", "greater china": "Greater China", "greaterchina": "Greater China",
        "china (greater)": "Greater China", "greater china ": "Greater China",
        "amer": "Americas", "north america": "Americas", "americas": "Americas",
        "emea": "EMEA", "europe": "EMEA",
        "apac": "APAC (Others)", "apac others": "APAC (Others)", "apac (others)": "APAC (Others)"
    },
    "Country": {
        "china": "China", "prc": "China", "us": "United States", "usa": "United States",
        "united states": "United States", "uk": "United Kingdom", "s. korea": "South Korea",
        "korea": "South Korea", "holland": "Netherlands", "the netherlands": "Netherlands",
        "hk": "Hong Kong"
    },
    "Customer_Type": {
        "oem": "OEM", "tier-1": "Tier-1 Supplier", "tier 1 supplier": "Tier-1 Supplier",
        "tier-1 supplier": "Tier-1 Supplier", "distrib.": "Distributor", "distributor": "Distributor",
        "contract mfr": "Contract Manufacturer", "contract manufacturer": "Contract Manufacturer"
    },
    "End_Market": {
        "auto": "Automotive", "automotive": "Automotive",
        "industrial and iot": "Industrial & IoT", "industrial/iot": "Industrial & IoT",
        "industrial & iot": "Industrial & IoT", "mobile": "Mobile",
        "comm infrastructure": "Communication Infrastructure", "comms infrastructure": "Communication Infrastructure",
        "communication infrastructure": "Communication Infrastructure"
    },
    "Product_Family": {
        "secure identification and nfc": "Secure Identification & NFC", "secure id & nfc": "Secure Identification & NFC",
        "secure identification & nfc": "Secure Identification & NFC",
        "analog and power mgmt": "Analog & Power Management", "analog & power management": "Analog & Power Management",
        "automotive radar": "Automotive Radar", "auto radar": "Automotive Radar",
        "auto processors": "Automotive Processors", "automotive processors": "Automotive Processors",
        "connectivity and wireless": "Connectivity & Wireless", "connectivity & wireless": "Connectivity & Wireless",
        "industrial mcus": "Industrial Microcontrollers", "industrial microcontrollers": "Industrial Microcontrollers",
        "rf power": "RF Power"
    },
    "Manufacturing_Site": {
        "nijmegen": "Nijmegen (Netherlands)", "nijmegen (netherlands)": "Nijmegen (Netherlands)",
        "austin": "Austin (USA)", "austin, usa": "Austin (USA)", "austin (usa)": "Austin (USA)",
        "chandler": "Chandler (USA)", "chandler, usa": "Chandler (USA)", "chandler (usa)": "Chandler (USA)",
        "kaohsiung": "Kaohsiung (Taiwan)", "kaohsiung (taiwan)": "Kaohsiung (Taiwan)",
        "outsourced": "Outsourced Foundry", "foundry (outsourced)": "Outsourced Foundry",
        "outsourced foundry": "Outsourced Foundry"
    },
    "Sales_Channel": {
        "direct sales": "Direct", "direct": "Direct", "distribution": "Distributor",
        "distributor": "Distributor", "web": "Online", "online": "Online"
    },
    "Contract_Type": {
        "spot": "Spot Order", "spot order": "Spot Order", "long term agreement": "Long-Term Agreement",
        "long-term agreement": "Long-Term Agreement", "lta": "Long-Term Agreement"
    }
}

for col, mapping in category_maps.items():
    before = clean[col].copy()
    lower_map = {k.lower(): v for k, v in mapping.items()}
    clean[col] = clean[col].apply(lambda x: lower_map.get(str(x).strip().lower(), x) if pd.notna(x) else x)
    changed = int((before.fillna("<NA>").astype(str) != clean[col].fillna("<NA>").astype(str)).sum())
    cleaning_log.append({"Step": f"Standardise {col}", "Records_Affected": changed,
                         "Action": "Mapped spelling/case variants to data-dictionary labels; unmatched values retained for review."})

# Missing categorical values are labelled Unknown for grouping; this does not invent a category value.
for col in category_cols:
    clean[col] = clean[col].fillna("Unknown").astype(str)

# 3.4 Convert date and numeric columns to correct data types.
clean["Order_Date"] = pd.to_datetime(clean["Order_Date"], errors="coerce")
for col in numeric_cols:
    clean[col] = pd.to_numeric(clean[col], errors="coerce")

# Dates outside the workbook's stated coverage period are treated as invalid.
invalid_dates = clean["Order_Date"].notna() & ~clean["Order_Date"].between("2025-01-01", "2026-09-30")
clean.loc[invalid_dates, "Order_Date"] = pd.NaT
cleaning_log.append({"Step": "Order_Date validation", "Records_Affected": int(invalid_dates.sum()),
                     "Action": "Dates outside 01-Jan-2025 to 30-Sep-2026 changed to missing."})

# 3.5 Apply explicit business rules from the Data Details worksheet.
invalid_rules = {
    "Order_Quantity_K": clean["Order_Quantity_K"] <= 0,
    "Unit_Price_USD": clean["Unit_Price_USD"] <= 0,
    "Discount_Pct": ~clean["Discount_Pct"].between(0, 100),
    "Gross_Margin_Pct": ~clean["Gross_Margin_Pct"].between(0, 100),
    "Promised_Lead_Time_Days": clean["Promised_Lead_Time_Days"] <= 0,
    "Lead_Time_Days": (clean["Lead_Time_Days"] <= 0) | (clean["Lead_Time_Days"] == 999),
    "Defect_PPM": clean["Defect_PPM"] < 0,
    "Customer_Satisfaction_Score": ~clean["Customer_Satisfaction_Score"].between(1, 10),
    "Order_Value_USD_K": clean["Order_Value_USD_K"] <= 0
}

for col, mask in invalid_rules.items():
    count = int(mask.fillna(False).sum())
    clean.loc[mask.fillna(False), col] = np.nan
    cleaning_log.append({"Step": f"Validate {col}", "Records_Affected": count,
                         "Action": "Values violating the workbook's business rules changed to missing; rows retained."})

# 3.6 Recalculate order value for validation, but preserve the supplied value.
clean["Calculated_Order_Value_USD_K"] = (
    clean["Order_Quantity_K"] * clean["Unit_Price_USD"] * (1 - clean["Discount_Pct"] / 100)
)
clean["Order_Value_Difference_USD_K"] = clean["Order_Value_USD_K"] - clean["Calculated_Order_Value_USD_K"]
clean["Order_Value_Check"] = np.where(
    clean[["Order_Value_USD_K", "Calculated_Order_Value_USD_K"]].notna().all(axis=1),
    np.where(clean["Order_Value_Difference_USD_K"].abs() <= 0.10, "Within tolerance", "Review discrepancy"),
    "Cannot verify - missing input"
)

# 3.7 Recalculate on-time status from promised vs actual lead time.
clean["Original_On_Time_Delivery"] = clean["On_Time_Delivery"].replace({"Unknown": np.nan})
clean["On_Time_Delivery"] = np.where(
    clean[["Lead_Time_Days", "Promised_Lead_Time_Days"]].notna().all(axis=1),
    np.where(clean["Lead_Time_Days"] <= clean["Promised_Lead_Time_Days"], "Yes", "No"),
    "Unknown"
)
clean["Delivery_Flag_Changed"] = (
    clean["Original_On_Time_Delivery"].astype(str).str.strip().str.lower().map(
        {"yes": "Yes", "y": "Yes", "no": "No", "n": "No"}
    ).fillna("Unknown") != clean["On_Time_Delivery"]
)

# 3.8 Create operational features.
clean["Delay_Days"] = np.where(
    clean[["Lead_Time_Days", "Promised_Lead_Time_Days"]].notna().all(axis=1),
    (clean["Lead_Time_Days"] - clean["Promised_Lead_Time_Days"]).clip(lower=0), np.nan
)
clean["Lead_Time_Difference_Days"] = clean["Lead_Time_Days"] - clean["Promised_Lead_Time_Days"]
clean["Month"] = clean["Order_Date"].dt.to_period("M").astype("string")
clean["Gross_Profit_USD_K_Est"] = clean["Order_Value_USD_K"] * clean["Gross_Margin_Pct"] / 100

print("\nCLEANED DATASET SHAPE:", clean.shape)
print("Remaining exact duplicate rows:", clean.duplicated().sum())
print("Remaining duplicate Order_IDs:", clean["Order_ID"].duplicated().sum())
print("\nMISSING VALUES AFTER RULE-BASED CLEANING")
display(clean.isna().sum().to_frame("Missing_After_Cleaning"))

# Save cleaning log and cleaned data.
cleaning_log_df = pd.DataFrame(cleaning_log)
cleaning_log_df.to_csv(f"{OUTPUT_DIR}/cleaning_log.csv", index=False)
clean.to_csv(f"{OUTPUT_DIR}/cleaned_orders.csv", index=False)

# --------------------------- SECTION 4 ---------------------------
# Outlier detection using IQR. Outliers are flagged, not automatically deleted.

iqr_rows = []
for col in numeric_cols:
    series = clean[col].dropna()
    if len(series) == 0:
        continue
    q1 = series.quantile(0.25)
    q3 = series.quantile(0.75)
    iqr = q3 - q1
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    count = int(((series < lower) | (series > upper)).sum())
    iqr_rows.append({"Variable": col, "Q1": q1, "Q3": q3, "IQR": iqr,
                     "Lower_Bound": lower, "Upper_Bound": upper, "Outlier_Count": count})

iqr_summary = pd.DataFrame(iqr_rows)
print("\nIQR OUTLIER SUMMARY - REVIEW BEFORE TREATMENT")
display(iqr_summary.round(2))
iqr_summary.to_csv(f"{OUTPUT_DIR}/iqr_outlier_summary.csv", index=False)

# Boxplots for numeric variables.
for col in numeric_cols:
    plt.figure(figsize=(8, 3))
    sns.boxplot(x=clean[col], color="skyblue")
    plt.title(f"Box Plot - {col}")
    plt.xlabel(col)
    plt.tight_layout()
    plt.show()

# --------------------------- SECTION 5 ---------------------------
# Descriptive statistics: mean, median, mode, variance, SD and quartiles

print("\nNUMERICAL DESCRIPTIVE STATISTICS")
display(clean[numeric_cols].describe().T.round(2))

stats_table = pd.DataFrame({
    "Mean": clean[numeric_cols].mean(),
    "Median": clean[numeric_cols].median(),
    "Mode": clean[numeric_cols].mode().iloc[0],
    "Variance": clean[numeric_cols].var(),
    "Standard_Deviation": clean[numeric_cols].std(),
    "Minimum": clean[numeric_cols].min(),
    "Q1": clean[numeric_cols].quantile(0.25),
    "Q2_Median": clean[numeric_cols].quantile(0.50),
    "Q3": clean[numeric_cols].quantile(0.75),
    "Maximum": clean[numeric_cols].max()
}).round(3)
display(stats_table)
stats_table.to_csv(f"{OUTPUT_DIR}/descriptive_statistics.csv")

print("\nCATEGORICAL FREQUENCIES")
for col in category_cols:
    print("\n", col)
    display(clean[col].value_counts(dropna=False).to_frame("Count"))

# Missing-value heatmap.
plt.figure(figsize=(14, 5))
sns.heatmap(raw.isna(), cbar=False, yticklabels=False)
plt.title("Missing Values in Original Dataset")
plt.xlabel("Variables")
plt.tight_layout()
plt.show()

# --------------------------- SECTION 6 ---------------------------
# General EDA: distributions, category counts, relationships and correlation

for col in ["Order_Value_USD_K", "Gross_Margin_Pct", "Order_Quantity_K", "Discount_Pct",
            "Lead_Time_Days", "Defect_PPM", "Customer_Satisfaction_Score"]:
    plt.figure(figsize=(8, 4))
    sns.histplot(clean[col].dropna(), kde=True, bins=30, color="steelblue")
    plt.title(f"Distribution of {col}")
    plt.xlabel(col)
    plt.ylabel("Frequency")
    plt.tight_layout()
    plt.show()

for col in ["Region", "End_Market", "Customer_Type", "Product_Family", "Manufacturing_Site", "Contract_Type"]:
    plt.figure(figsize=(10, 4))
    order = clean[col].value_counts().index
    sns.countplot(data=clean, y=col, order=order, color="steelblue")
    plt.title(f"Order Count by {col}")
    plt.xlabel("Number of order lines")
    plt.ylabel(col)
    plt.tight_layout()
    plt.show()

correlation_cols = [
    "Order_Quantity_K", "Unit_Price_USD", "Discount_Pct", "Order_Value_USD_K",
    "Gross_Margin_Pct", "Promised_Lead_Time_Days", "Lead_Time_Days",
    "Delay_Days", "Defect_PPM", "Customer_Satisfaction_Score"
]
correlation_matrix = clean[correlation_cols].corr(numeric_only=True)
print("\nCORRELATION MATRIX")
display(correlation_matrix.round(2))
plt.figure(figsize=(11, 8))
sns.heatmap(correlation_matrix, annot=True, cmap="coolwarm", center=0, fmt=".2f")
plt.title("Correlation Heatmap - Key Numeric Variables")
plt.tight_layout()
plt.show()

# --------------------------- SECTION 7 ---------------------------
# BUSINESS PROBLEM 1: Revenue and margin hot spots
# Which regions, end markets and product families bring revenue and margin?

segment_cols = ["Region", "End_Market", "Product_Family"]
for segment in segment_cols:
    summary = clean.groupby(segment, dropna=False).agg(
        Order_Lines=("Order_ID", "count"),
        Revenue_USD_K=("Order_Value_USD_K", "sum"),
        Average_Gross_Margin_Pct=("Gross_Margin_Pct", "mean"),
        Estimated_Gross_Profit_USD_K=("Gross_Profit_USD_K_Est", "sum")
    ).reset_index().sort_values("Revenue_USD_K", ascending=False)
    print(f"\nREVENUE AND MARGIN BY {segment}")
    display(summary.round(2))
    summary.to_csv(f"{OUTPUT_DIR}/problem1_{segment.lower()}_summary.csv", index=False)

# Combined region x end-market heatmaps.
revenue_pivot = clean.pivot_table(index="Region", columns="End_Market", values="Order_Value_USD_K", aggfunc="sum")
margin_pivot = clean.pivot_table(index="Region", columns="End_Market", values="Gross_Margin_Pct", aggfunc="mean")

plt.figure(figsize=(10, 5))
sns.heatmap(revenue_pivot, annot=True, fmt=".0f", cmap="YlGnBu")
plt.title("Revenue (USD '000) by Region and End Market")
plt.tight_layout()
plt.show()

plt.figure(figsize=(10, 5))
sns.heatmap(margin_pivot, annot=True, fmt=".1f", cmap="RdYlGn", center=margin_pivot.stack().mean())
plt.title("Average Gross Margin (%) by Region and End Market")
plt.tight_layout()
plt.show()

# Ranked revenue and margin plots.
for segment in ["Region", "End_Market", "Product_Family"]:
    s = clean.groupby(segment).agg(Revenue=("Order_Value_USD_K", "sum"),
                                   Avg_Margin=("Gross_Margin_Pct", "mean")).sort_values("Revenue", ascending=False)
    plt.figure(figsize=(10, 4))
    sns.barplot(x=s["Revenue"].values, y=s.index, color="steelblue")
    plt.title(f"Revenue by {segment}")
    plt.xlabel("Revenue (USD '000)")
    plt.ylabel(segment)
    plt.tight_layout()
    plt.show()

# Monthly revenue trend as supporting view for Problem 1.
monthly_revenue = clean.dropna(subset=["Order_Date"]).set_index("Order_Date").resample("MS")["Order_Value_USD_K"].sum()
plt.figure(figsize=(12, 4))
monthly_revenue.plot(marker="o")
plt.title("Monthly Revenue Trend")
plt.ylabel("Revenue (USD '000)")
plt.xlabel("Month")
plt.tight_layout()
plt.show()

# --------------------------- SECTION 8 ---------------------------
# BUSINESS PROBLEM 2: Demand trend and seasonality

monthly = clean.dropna(subset=["Order_Date"]).copy()
monthly["Month_Start"] = monthly["Order_Date"].dt.to_period("M").dt.to_timestamp()
monthly_demand = monthly.groupby("Month_Start").agg(
    Order_Quantity_K=("Order_Quantity_K", "sum"),
    Revenue_USD_K=("Order_Value_USD_K", "sum"),
    Order_Lines=("Order_ID", "count")
).reset_index().sort_values("Month_Start")
monthly_demand["Quantity_3M_Rolling_Avg"] = monthly_demand["Order_Quantity_K"].rolling(3, min_periods=1).mean()
monthly_demand["Revenue_3M_Rolling_Avg"] = monthly_demand["Revenue_USD_K"].rolling(3, min_periods=1).mean()
print("\nMONTHLY DEMAND AND REVENUE")
display(monthly_demand.round(2))
monthly_demand.to_csv(f"{OUTPUT_DIR}/problem2_monthly_demand.csv", index=False)

plt.figure(figsize=(12, 4))
plt.plot(monthly_demand["Month_Start"], monthly_demand["Order_Quantity_K"], marker="o", label="Monthly quantity")
plt.plot(monthly_demand["Month_Start"], monthly_demand["Quantity_3M_Rolling_Avg"], linewidth=2, label="3-month rolling average")
plt.title("Monthly Demand and 3-Month Rolling Average")
plt.ylabel("Order Quantity (thousand units)")
plt.xlabel("Month")
plt.legend()
plt.tight_layout()
plt.show()

# Animation of cumulative monthly demand growth (requested in the workbook).
fig, ax = plt.subplots(figsize=(10, 4))
months_for_animation = monthly_demand["Month_Start"].tolist()
quantities_for_animation = monthly_demand["Order_Quantity_K"].tolist()
line, = ax.plot([], [], marker="o")
ax.set_xlim(min(months_for_animation), max(months_for_animation))
ax.set_ylim(0, max(quantities_for_animation) * 1.15)
ax.set_title("Animated Monthly Demand Growth")
ax.set_xlabel("Month")
ax.set_ylabel("Order Quantity (thousand units)")
ax.tick_params(axis="x", rotation=30)

def update_demand_animation(frame):
    line.set_data(months_for_animation[:frame + 1], quantities_for_animation[:frame + 1])
    return line,

demand_animation = FuncAnimation(fig, update_demand_animation, frames=len(months_for_animation),
                                  interval=350, blit=True, repeat=False)
display(HTML(demand_animation.to_jshtml()))
plt.close(fig)

market_monthly = monthly.pivot_table(index="Month_Start", columns="End_Market", values="Order_Quantity_K", aggfunc="sum", fill_value=0)
market_monthly.plot(kind="area", stacked=True, figsize=(13, 5), alpha=0.8)
plt.title("Monthly Demand by End Market")
plt.ylabel("Order Quantity (thousand units)")
plt.xlabel("Month")
plt.tight_layout()
plt.show()

contract_monthly = monthly.pivot_table(index="Month_Start", columns="Contract_Type", values="Order_Quantity_K", aggfunc="sum", fill_value=0)
contract_monthly.plot(marker="o", figsize=(12, 4))
plt.title("Monthly Demand: Long-Term Agreements vs Spot Orders")
plt.ylabel("Order Quantity (thousand units)")
plt.xlabel("Month")
plt.tight_layout()
plt.show()

# Monthly demand by end market for the demand calendar.
demand_calendar = monthly.groupby(["End_Market", "Month_Start"]).agg(
    Quantity_K=("Order_Quantity_K", "sum"), Revenue_USD_K=("Order_Value_USD_K", "sum")
).reset_index()
display(demand_calendar.head(20))
demand_calendar.to_csv(f"{OUTPUT_DIR}/problem2_demand_calendar.csv", index=False)

# --------------------------- SECTION 9 ---------------------------
# BUSINESS PROBLEM 3: What drives gross margin?
# Multiple regression, categorical predictors and Discount x Customer_Type interaction.

reg3_cols = ["Gross_Margin_Pct", "Discount_Pct", "Unit_Price_USD", "Order_Quantity_K",
             "Contract_Type", "Customer_Type", "Product_Family"]
reg3 = clean[reg3_cols].dropna().copy()

print("\nPROBLEM 3 REGRESSION SAMPLE SIZE:", len(reg3))

# Model 1: Main effects only.
model3_base = smf.ols(
    "Gross_Margin_Pct ~ Discount_Pct + Unit_Price_USD + Order_Quantity_K + C(Contract_Type) + C(Customer_Type) + C(Product_Family)",
    data=reg3
).fit()

# Model 2: Discount effect allowed to differ by customer type.
model3_interaction = smf.ols(
    "Gross_Margin_Pct ~ Discount_Pct * C(Customer_Type) + Unit_Price_USD + Order_Quantity_K + C(Contract_Type) + C(Product_Family)",
    data=reg3
).fit()

print("\nMODEL 1: MAIN EFFECTS")
print(model3_base.summary())
print("\nMODEL 2: DISCOUNT x CUSTOMER TYPE")
print(model3_interaction.summary())

model3_comparison = pd.DataFrame({
    "Model": ["Main effects", "Discount x Customer Type"],
    "R_squared": [model3_base.rsquared, model3_interaction.rsquared],
    "Adjusted_R_squared": [model3_base.rsquared_adj, model3_interaction.rsquared_adj],
    "AIC": [model3_base.aic, model3_interaction.aic],
    "BIC": [model3_base.bic, model3_interaction.bic],
    "RMSE_in_sample": [np.sqrt(np.mean(model3_base.resid**2)), np.sqrt(np.mean(model3_interaction.resid**2))],
    "MAE_in_sample": [np.mean(np.abs(model3_base.resid)), np.mean(np.abs(model3_interaction.resid))]
})
print("\nMODEL COMPARISON")
display(model3_comparison.round(4))
model3_comparison.to_csv(f"{OUTPUT_DIR}/problem3_model_comparison.csv", index=False)

print("\nMODEL 2 COEFFICIENTS AND P-VALUES")
model3_coefficients = pd.DataFrame({"Coefficient": model3_interaction.params,
                                    "P_Value": model3_interaction.pvalues,
                                    "Confidence_Lower": model3_interaction.conf_int()[0],
                                    "Confidence_Upper": model3_interaction.conf_int()[1]})
display(model3_coefficients.round(4))
model3_coefficients.to_csv(f"{OUTPUT_DIR}/problem3_regression_coefficients.csv")

# Residual diagnostics.
plt.figure(figsize=(7, 4))
sns.scatterplot(x=model3_interaction.fittedvalues, y=model3_interaction.resid, alpha=0.5, color="steelblue")
plt.axhline(0, linestyle="--", color="red")
plt.title("Problem 3: Residuals vs Fitted Values")
plt.xlabel("Fitted gross margin (%)")
plt.ylabel("Residuals")
plt.tight_layout()
plt.show()

plt.figure(figsize=(7, 4))
sns.histplot(model3_interaction.resid, kde=True, color="steelblue")
plt.title("Problem 3: Regression Residual Distribution")
plt.xlabel("Residual")
plt.tight_layout()
plt.show()

# Visual relationship between discount and gross margin by customer type.
plt.figure(figsize=(9, 5))
sns.scatterplot(data=reg3, x="Discount_Pct", y="Gross_Margin_Pct", hue="Customer_Type", alpha=0.55, palette="tab10")
plt.title("Discount and Gross Margin by Customer Type")
plt.tight_layout()
plt.show()

# Group-level comparison used to develop discount policy.
discount_margin_summary = clean.groupby("Customer_Type").agg(
    Average_Discount_Pct=("Discount_Pct", "mean"),
    Average_Gross_Margin_Pct=("Gross_Margin_Pct", "mean"),
    Order_Lines=("Order_ID", "count"),
    Revenue_USD_K=("Order_Value_USD_K", "sum")
).reset_index().sort_values("Average_Gross_Margin_Pct", ascending=False)
display(discount_margin_summary.round(2))
discount_margin_summary.to_csv(f"{OUTPUT_DIR}/problem3_customer_type_summary.csv", index=False)

# --------------------------- SECTION 10 --------------------------
# BUSINESS PROBLEM 4: Delivery reliability and customer satisfaction

site_summary = clean.groupby(["Manufacturing_Site", "End_Market"]).agg(
    Order_Lines=("Order_ID", "count"),
    On_Time_Rate_Pct=("On_Time_Delivery", lambda x: (x == "Yes").mean() * 100),
    Average_Lead_Time_Days=("Lead_Time_Days", "mean"),
    Average_Delay_Days=("Delay_Days", "mean"),
    Average_Defect_PPM=("Defect_PPM", "mean"),
    Average_Satisfaction=("Customer_Satisfaction_Score", "mean")
).reset_index().sort_values(["On_Time_Rate_Pct", "Average_Defect_PPM"], ascending=[True, False])
print("\nDELIVERY AND QUALITY PERFORMANCE BY SITE AND END MARKET")
display(site_summary.round(2))
site_summary.to_csv(f"{OUTPUT_DIR}/problem4_site_performance.csv", index=False)

# Box plot and violin plot by manufacturing site.
plt.figure(figsize=(12, 5))
sns.boxplot(data=clean, x="Manufacturing_Site", y="Delay_Days", color="skyblue")
plt.title("Delivery Delay by Manufacturing Site")
plt.xticks(rotation=25, ha="right")
plt.tight_layout()
plt.show()

plt.figure(figsize=(12, 5))
sns.violinplot(data=clean, x="Manufacturing_Site", y="Customer_Satisfaction_Score", inner="quartile", color="skyblue")
plt.title("Customer Satisfaction by Manufacturing Site")
plt.xticks(rotation=25, ha="right")
plt.tight_layout()
plt.show()

# Strip plot: individual order-level satisfaction observations by site.
plt.figure(figsize=(12, 5))
sns.stripplot(data=clean, x="Manufacturing_Site", y="Customer_Satisfaction_Score",
              jitter=0.25, alpha=0.35, color="steelblue")
plt.title("Individual Customer Satisfaction Scores by Manufacturing Site")
plt.xticks(rotation=25, ha="right")
plt.tight_layout()
plt.show()

plt.figure(figsize=(10, 5))
sns.scatterplot(data=clean, x="Delay_Days", y="Customer_Satisfaction_Score", hue="End_Market", alpha=0.6, palette="tab10")
plt.title("Delivery Delay and Customer Satisfaction")
plt.tight_layout()
plt.show()

plt.figure(figsize=(10, 5))
sns.scatterplot(data=clean, x="Defect_PPM", y="Customer_Satisfaction_Score", hue="End_Market", alpha=0.6, palette="tab10")
plt.title("Defect Rate and Customer Satisfaction")
plt.tight_layout()
plt.show()

# Regression: satisfaction explained by delay, defects and end market; interaction by end market.
reg4_cols = ["Customer_Satisfaction_Score", "Delay_Days", "Defect_PPM", "End_Market", "Manufacturing_Site"]
reg4 = clean[reg4_cols].dropna().copy()
print("\nPROBLEM 4 REGRESSION SAMPLE SIZE:", len(reg4))

model4_base = smf.ols(
    "Customer_Satisfaction_Score ~ Delay_Days + Defect_PPM + C(End_Market) + C(Manufacturing_Site)",
    data=reg4
).fit()

model4_interaction = smf.ols(
    "Customer_Satisfaction_Score ~ Delay_Days + Defect_PPM * C(End_Market) + C(Manufacturing_Site)",
    data=reg4
).fit()

print("\nPROBLEM 4 MODEL 1: MAIN EFFECTS")
print(model4_base.summary())
print("\nPROBLEM 4 MODEL 2: DEFECTS x END MARKET")
print(model4_interaction.summary())

model4_comparison = pd.DataFrame({
    "Model": ["Main effects", "Defect x End Market"],
    "R_squared": [model4_base.rsquared, model4_interaction.rsquared],
    "Adjusted_R_squared": [model4_base.rsquared_adj, model4_interaction.rsquared_adj],
    "AIC": [model4_base.aic, model4_interaction.aic],
    "BIC": [model4_base.bic, model4_interaction.bic],
    "RMSE_in_sample": [np.sqrt(np.mean(model4_base.resid**2)), np.sqrt(np.mean(model4_interaction.resid**2))],
    "MAE_in_sample": [np.mean(np.abs(model4_base.resid)), np.mean(np.abs(model4_interaction.resid))]
})
print("\nPROBLEM 4 MODEL COMPARISON")
display(model4_comparison.round(4))
model4_comparison.to_csv(f"{OUTPUT_DIR}/problem4_model_comparison.csv", index=False)

model4_coefficients = pd.DataFrame({"Coefficient": model4_interaction.params,
                                    "P_Value": model4_interaction.pvalues,
                                    "Confidence_Lower": model4_interaction.conf_int()[0],
                                    "Confidence_Upper": model4_interaction.conf_int()[1]})
display(model4_coefficients.round(4))
model4_coefficients.to_csv(f"{OUTPUT_DIR}/problem4_regression_coefficients.csv")

plt.figure(figsize=(7, 4))
sns.scatterplot(x=model4_interaction.fittedvalues, y=model4_interaction.resid, alpha=0.5, color="steelblue")
plt.axhline(0, linestyle="--", color="red")
plt.title("Problem 4: Residuals vs Fitted Values")
plt.xlabel("Fitted satisfaction score")
plt.ylabel("Residuals")
plt.tight_layout()
plt.show()

# Additional PCA index: exploratory supply and quality performance index.
# Higher score is oriented toward lower delays, lower defects and higher satisfaction.
pca_cols = ["Delay_Days", "Defect_PPM", "Customer_Satisfaction_Score"]
pca_data = clean[pca_cols].copy()
pca_imputer = SimpleImputer(strategy="median")
pca_filled = pd.DataFrame(pca_imputer.fit_transform(pca_data), columns=pca_cols, index=clean.index)
scaler = StandardScaler()
pca_scaled = scaler.fit_transform(pca_filled)
pca_model = PCA()
pca_scores = pca_model.fit_transform(pca_scaled)

pc1_loadings = pd.Series(pca_model.components_[0], index=pca_cols)
# Orient PC1 so that higher index is associated with better delivery/quality outcomes.
favourable_direction = (-pca_scaled[:, 0] - pca_scaled[:, 1] + pca_scaled[:, 2])
orientation = 1 if np.corrcoef(pca_scores[:, 0], favourable_direction)[0, 1] >= 0 else -1
pc1_score = pca_scores[:, 0] * orientation
index_min, index_max = pc1_score.min(), pc1_score.max()
clean["Supply_Quality_Performance_Index"] = 100 * (pc1_score - index_min) / (index_max - index_min)

print("\nPCA EXPLAINED VARIANCE RATIO")
print(pd.Series(pca_model.explained_variance_ratio_, index=[f"PC{i+1}" for i in range(len(pca_cols))]).round(4))
print("\nPC1 LOADINGS (orientation adjusted)")
display((pc1_loadings * orientation).to_frame("PC1_Loading").round(4))

pca_site_summary = clean.groupby("Manufacturing_Site").agg(
    Average_Performance_Index=("Supply_Quality_Performance_Index", "mean"),
    Order_Lines=("Order_ID", "count"),
    Average_Delay_Days=("Delay_Days", "mean"),
    Average_Defect_PPM=("Defect_PPM", "mean"),
    Average_Satisfaction=("Customer_Satisfaction_Score", "mean")
).reset_index().sort_values("Average_Performance_Index", ascending=False)
display(pca_site_summary.round(2))
pca_site_summary.to_csv(f"{OUTPUT_DIR}/problem4_pca_performance_index.csv", index=False)
# Refresh the cleaned export to include the additional PCA performance index.
clean.to_csv(f"{OUTPUT_DIR}/cleaned_orders.csv", index=False)

# --------------------------- SECTION 11 --------------------------
# SQLite database integration: Python creates database and loads cleaned data.

DB_PATH = f"{OUTPUT_DIR}/dap_capstone.db"
if os.path.exists(DB_PATH):
    os.remove(DB_PATH)

# Convert pandas nullable values to SQLite-compatible values.
sql_df = clean.copy()
sql_df["Order_Date"] = sql_df["Order_Date"].dt.strftime("%Y-%m-%d")
sql_df = sql_df.replace({pd.NaT: None})
sql_df = sql_df.where(pd.notna(sql_df), None)

conn = sqlite3.connect(DB_PATH)
sql_df.to_sql("orders_clean", conn, if_exists="replace", index=False)

# Confirm that the table has been loaded.
print("\nSQLITE TABLE INFORMATION")
display(pd.read_sql_query("PRAGMA table_info(orders_clean);", conn))
print("Rows loaded into SQLite:", pd.read_sql_query("SELECT COUNT(*) AS row_count FROM orders_clean;", conn).iloc[0, 0])

# Create small dimension tables to demonstrate meaningful JOIN operations.
for table, col in [("dim_region", "Region"), ("dim_end_market", "End_Market"),
                   ("dim_site", "Manufacturing_Site"), ("dim_customer_type", "Customer_Type")]:
    conn.execute(f"DROP TABLE IF EXISTS {table}")
    conn.execute(f"CREATE TABLE {table} AS SELECT DISTINCT [{col}] AS name FROM orders_clean WHERE [{col}] IS NOT NULL")
conn.commit()

# SQL examples run from Python so the outputs can be checked against Python summaries.
sql_queries = {
    "Q1_Revenue_By_Region": """
        SELECT Region, COUNT(*) AS Order_Lines,
               ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
               ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
        FROM orders_clean
        GROUP BY Region
        ORDER BY Revenue_USD_K DESC;
    """,
    "Q1_Revenue_By_Market_And_Product": """
        SELECT End_Market, Product_Family,
               ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
               ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
        FROM orders_clean
        GROUP BY End_Market, Product_Family
        ORDER BY Revenue_USD_K DESC;
    """,
    "Q1_HAVING_High_Revenue_Segments": """
        SELECT Region, End_Market,
               ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K
        FROM orders_clean
        GROUP BY Region, End_Market
        HAVING SUM(Order_Value_USD_K) > 10000
        ORDER BY Revenue_USD_K DESC;
    """,
    "Q2_Monthly_Demand": """
        SELECT strftime('%Y-%m', Order_Date) AS Order_Month,
               ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K,
               ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
               COUNT(*) AS Order_Lines
        FROM orders_clean
        WHERE Order_Date IS NOT NULL
        GROUP BY strftime('%Y-%m', Order_Date)
        ORDER BY Order_Month;
    """,
    "Q2_Demand_By_Market": """
        SELECT strftime('%Y-%m', Order_Date) AS Order_Month, End_Market,
               ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K
        FROM orders_clean
        WHERE Order_Date IS NOT NULL
        GROUP BY strftime('%Y-%m', Order_Date), End_Market
        ORDER BY Order_Month, End_Market;
    """,
    "Q2_Contract_Type_Demand": """
        SELECT Contract_Type, ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K,
               COUNT(*) AS Order_Lines
        FROM orders_clean
        GROUP BY Contract_Type
        ORDER BY Quantity_K DESC;
    """,
    "Q3_Margin_By_Customer_Type": """
        SELECT Customer_Type, COUNT(*) AS Order_Lines,
               ROUND(AVG(Discount_Pct), 2) AS Average_Discount_Pct,
               ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct,
               ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K
        FROM orders_clean
        GROUP BY Customer_Type
        HAVING COUNT(*) >= 20
        ORDER BY Average_Gross_Margin_Pct DESC;
    """,
    "Q3_Discount_Bands": """
        SELECT CASE
                 WHEN Discount_Pct < 5 THEN 'Below 5%'
                 WHEN Discount_Pct < 10 THEN '5% to below 10%'
                 WHEN Discount_Pct < 15 THEN '10% to below 15%'
                 ELSE '15% and above'
               END AS Discount_Band,
               COUNT(*) AS Order_Lines,
               ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
        FROM orders_clean
        WHERE Discount_Pct IS NOT NULL AND Gross_Margin_Pct IS NOT NULL
        GROUP BY Discount_Band
        ORDER BY Average_Gross_Margin_Pct DESC;
    """,
    "Q4_On_Time_By_Site": """
        SELECT Manufacturing_Site,
               COUNT(*) AS Order_Lines,
               ROUND(100.0 * SUM(CASE WHEN On_Time_Delivery = 'Yes' THEN 1 ELSE 0 END) / COUNT(*), 2) AS On_Time_Rate_Pct,
               ROUND(AVG(Delay_Days), 2) AS Average_Delay_Days,
               ROUND(AVG(Defect_PPM), 2) AS Average_Defect_PPM,
               ROUND(AVG(Customer_Satisfaction_Score), 2) AS Average_Satisfaction
        FROM orders_clean
        GROUP BY Manufacturing_Site
        ORDER BY On_Time_Rate_Pct ASC;
    """,
    "Q4_Automotive_Quality": """
        SELECT Manufacturing_Site,
               COUNT(*) AS Automotive_Order_Lines,
               ROUND(AVG(Delay_Days), 2) AS Average_Delay_Days,
               ROUND(AVG(Defect_PPM), 2) AS Average_Defect_PPM,
               ROUND(AVG(Customer_Satisfaction_Score), 2) AS Average_Satisfaction
        FROM orders_clean
        WHERE End_Market = 'Automotive'
        GROUP BY Manufacturing_Site
        ORDER BY Average_Defect_PPM DESC;
    """,
    "JOIN_Orders_With_Region_Dimension": """
        SELECT o.Order_ID, r.name AS Region, o.End_Market, o.Order_Value_USD_K
        FROM orders_clean AS o
        INNER JOIN dim_region AS r ON o.Region = r.name
        ORDER BY o.Order_Date
        LIMIT 20;
    """
}

for query_name, query in sql_queries.items():
    print("\n", "=" * 75, "\n", query_name)
    result = pd.read_sql_query(query, conn)
    display(result.head(20))
    result.to_csv(f"{OUTPUT_DIR}/{query_name}.csv", index=False)

conn.close()
print("\nSQLite database saved at:", DB_PATH)

# --------------------------- SECTION 12 --------------------------
# Export a concise data dictionary and all output files.

data_dictionary = pd.DataFrame([
    ["Order_ID", "Identifier", "Unique order-line code"],
    ["Order_Date", "Date", "Date on which order was placed"],
    ["Region", "Category", "Customer sales region"],
    ["Country", "Category", "Customer country"],
    ["Customer_Type", "Category", "Type of customer"],
    ["End_Market", "Category", "Business end market"],
    ["Product_Family", "Category", "Product family"],
    ["Manufacturing_Site", "Category", "Manufacturing location"],
    ["Sales_Channel", "Category", "Sales channel"],
    ["Contract_Type", "Category", "Commercial agreement type"],
    ["Order_Quantity_K", "Numeric", "Order quantity in thousand units"],
    ["Unit_Price_USD", "Numeric", "Selling price in USD per unit"],
    ["Discount_Pct", "Numeric", "Discount percentage"],
    ["Order_Value_USD_K", "Numeric", "Order value after discount, USD thousand"],
    ["Gross_Margin_Pct", "Numeric", "Gross margin percentage"],
    ["Promised_Lead_Time_Days", "Numeric", "Promised delivery lead time in days"],
    ["Lead_Time_Days", "Numeric", "Actual delivery lead time in days"],
    ["On_Time_Delivery", "Category", "Recomputed on-time delivery flag"],
    ["Defect_PPM", "Numeric", "Defects per million"],
    ["Customer_Satisfaction_Score", "Numeric", "Customer satisfaction score, 1 to 10"]
], columns=["Variable", "Data_Type", "Description"])
data_dictionary.to_csv(f"{OUTPUT_DIR}/data_dictionary.csv", index=False)

# Export a compact Excel workbook containing permitted analytical outputs only.
# Check faculty restrictions before sharing any derived data or results externally.
with pd.ExcelWriter(f"{OUTPUT_DIR}/dap_capstone_analysis_outputs.xlsx", engine="openpyxl") as writer:
    cleaning_log_df.to_excel(writer, sheet_name="Cleaning_Log", index=False)
    iqr_summary.to_excel(writer, sheet_name="Outlier_Summary", index=False)
    stats_table.to_excel(writer, sheet_name="Descriptive_Stats")
    monthly_demand.to_excel(writer, sheet_name="Monthly_Demand", index=False)
    site_summary.to_excel(writer, sheet_name="Site_Performance", index=False)
    model3_comparison.to_excel(writer, sheet_name="Margin_Models", index=False)
    model4_comparison.to_excel(writer, sheet_name="Delivery_Models", index=False)
    pca_site_summary.to_excel(writer, sheet_name="PCA_Index", index=False)

print("\nANALYSIS COMPLETE")
print("Output folder:", OUTPUT_DIR)
print("Files created:")
for file_name in sorted(os.listdir(OUTPUT_DIR)):
    print(" -", file_name)

# To download the complete output folder as one ZIP file, run this final cell.
import shutil
zip_path = shutil.make_archive("/content/dap_capstone_outputs", "zip", OUTPUT_DIR)
files.download(zip_path)
