import pandas as pd
import re
import matplotlib.pyplot as plt

# ============================================================
# STUDENT LIFESTYLE DATA VISUALIZATION ASSIGNMENT
# Introduction to Data Science – B.Tech 2nd Year
# ============================================================

# -----------------------------
# 1. IMPORT DATA
# -----------------------------
# Put your CSV file in the same folder and change the name below.
FILE_NAME = "student_lifestyle_data.csv"

df = pd.read_csv(FILE_NAME)

print("\n===== ORIGINAL DATASET =====")
print(df.head())
print("\nDataset shape:", df.shape)


# -----------------------------
# 2. CLEAN TIME COLUMN
# -----------------------------
def clean_time_column(value):
    if pd.isna(value):
        return None

    v = str(value).lower().strip()

    # Combined values: "2 hr, 30 min", "2 hours 30 mins"
    combo = re.search(
        r'(\d+\.?\d*)\s*(?:hrs?|hours?|h)\b[,\s]*(\d+\.?\d*)\s*(?:mins?|minutes?)',
        v
    )

    if combo:
        return round(
            float(combo.group(1)) + float(combo.group(2)) / 60,
            2
        )

    # Half-hour expressions
    half_bonus = 0.5

    if "half" in v:
        v = v.replace("and a half", "")
        v = v.replace("and half", "")
        v = v.replace("half", "")
    else:
        half_bonus = 0

    # Minutes only: "30 mins"
    if "min" in v and not re.search(
        r'\d+\.?\d*\s*(?:hrs?|hours?|h)\b', v
    ):
        nums = re.findall(r'\d+\.?\d*', v)

        if nums:
            return round(float(nums[0]) / 60 + half_bonus, 2)

        return half_bonus if half_bonus else None

    # Remove hour words
    v_clean = re.sub(
        r'hrs?|hours?|h\b',
        '',
        v
    ).strip().strip(',').strip()

    numbers = re.findall(r'\d+\.?\d*', v_clean)

    # Ranges: "6 - 10" or "4 to 5"
    if ("to" in v_clean or "-" in v_clean) and len(numbers) == 2:
        low = float(numbers[0])
        high = float(numbers[1])
        return round((low + high) / 2 + half_bonus, 2)

    # Single number: "6 hours"
    if len(numbers) >= 1:
        return round(float(numbers[0]) + half_bonus, 2)

    return half_bonus if half_bonus else None


# -----------------------------
# 3. STANDARDIZE COLUMN NAMES
# -----------------------------
df.columns = (
    df.columns
      .str.strip()
      .str.lower()
      .str.replace(r"[^a-z0-9]+", "_", regex=True)
      .str.strip("_")
)

print("\n===== COLUMN NAMES =====")
print(df.columns.tolist())


# -----------------------------
# 4. AUTOMATIC COLUMN DETECTION
# -----------------------------
def find_column(possible_names):
    for name in possible_names:
        if name in df.columns:
            return name
    return None


screen_col = find_column([
    "daily_screen_time_hours",
    "daily_screen_time",
    "screen_time_hours",
    "screen_time"
])

social_col = find_column([
    "social_media_usage_hours",
    "social_media_usage",
    "social_media_hours"
])

sleep_col = find_column([
    "sleep_duration_hours",
    "sleep_duration",
    "sleep_hours",
    "sleep_time_hours"
])

study_col = find_column([
    "study_time_hours",
    "study_time",
    "study_hours"
])

entertainment_col = find_column([
    "favorite_entertainment_platform",
    "entertainment_platform",
    "favorite_platform"
])

programming_col = find_column([
    "preferred_programming_language",
    "programming_language",
    "preferred_language"
])

commute_col = find_column([
    "daily_commute_time",
    "commute_time"
])

coffee_col = find_column([
    "number_of_cups_of_coffee_tea_per_day",
    "cups_of_coffee_tea_per_day",
    "coffee_tea_cups",
    "coffee_tea"
])


# -----------------------------
# 5. CLEAN NUMERIC/TIME COLUMNS
# -----------------------------
time_columns = {
    "screen": screen_col,
    "social": social_col,
    "sleep": sleep_col,
    "study": study_col,
    "commute": commute_col,
}

for label, col in time_columns.items():
    if col is not None:
        df[col] = df[col].apply(clean_time_column)


# -----------------------------
# 6. CLEAN CATEGORICAL COLUMNS
# -----------------------------
for col in [entertainment_col, programming_col]:
    if col is not None:
        df[col] = (
            df[col]
            .astype("string")
            .str.strip()
            .str.title()
        )


# -----------------------------
# 7. TASK 1 – UNDERSTAND THE DATA
# -----------------------------
print("\n================================")
print("TASK 1 – UNDERSTAND THE DATA")
print("================================")

number_of_records = len(df)
number_of_attributes = len(df.columns)
missing_values = df.isna().sum()

print("Number of records:", number_of_records)
print("Number of attributes:", number_of_attributes)

print("\nMissing values by column:")
print(missing_values)

print("\nTotal missing values:", missing_values.sum())

# Save cleaned dataset
df.to_csv("cleaned_student_lifestyle_data.csv", index=False)


# -----------------------------
# CREATE OUTPUT FOLDER
# -----------------------------
output_folder = "charts"
import os
os.makedirs(output_folder, exist_ok=True)


# -----------------------------
# 8. VISUALIZATION 1
# BAR CHART – ENTERTAINMENT
# -----------------------------
if entertainment_col is not None:
    counts = df[entertainment_col].value_counts(dropna=True)

    plt.figure(figsize=(9, 6))
    counts.plot(kind="bar")
    plt.title("Favorite Entertainment Platform")
    plt.xlabel("Entertainment Platform")
    plt.ylabel("Number of Students")
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    plt.savefig(f"{output_folder}/1_bar_chart_entertainment_platform.png", dpi=300)
    plt.show()

    if len(counts) > 0:
        print("\nVisualization 1 observation:")
        print(f"{counts.index[0]} is the most selected entertainment platform "
              f"with {counts.iloc[0]} students.")


# -----------------------------
# 9. VISUALIZATION 2
# HISTOGRAM – SCREEN TIME
# -----------------------------
if screen_col is not None:
    screen_data = df[screen_col].dropna()

    plt.figure(figsize=(9, 6))
    plt.hist(screen_data, bins=8, edgecolor="black")
    plt.axvline(6, linestyle="--", linewidth=2, label="6 hours")
    plt.title("Distribution of Daily Screen Time")
    plt.xlabel("Daily Screen Time (hours)")
    plt.ylabel("Number of Students")
    plt.legend()
    plt.tight_layout()
    plt.savefig(f"{output_folder}/2_histogram_screen_time.png", dpi=300)
    plt.show()

    more_than_6 = (screen_data > 6).sum()

    print("\nVisualization 2 observation:")
    print(f"{more_than_6} student(s) spend more than 6 hours "
          f"per day on screens.")


# -----------------------------
# 10. VISUALIZATION 3
# PIE CHART – PROGRAMMING LANGUAGE
# -----------------------------
if programming_col is not None:
    language_counts = df[programming_col].value_counts(dropna=True)

    plt.figure(figsize=(8, 8))
    plt.pie(
        language_counts.values,
        labels=language_counts.index,
        autopct="%1.1f%%",
        startangle=90
    )
    plt.title("Preferred Programming Language")
    plt.tight_layout()
    plt.savefig(f"{output_folder}/3_pie_chart_programming_language.png", dpi=300)
    plt.show()

    if len(language_counts) > 0:
        print("\nVisualization 3 observation:")
        print(f"{language_counts.index[0]} has the largest share "
              f"among the preferred programming languages.")


# -----------------------------
# 11. VISUALIZATION 4
# SCATTER PLOT – STUDY VS SLEEP
# -----------------------------
if study_col is not None and sleep_col is not None:
    scatter_df = df[[study_col, sleep_col]].dropna()

    plt.figure(figsize=(9, 6))
    plt.scatter(
        scatter_df[study_col],
        scatter_df[sleep_col],
        alpha=0.75
    )
    plt.title("Study Time vs Sleep Duration")
    plt.xlabel("Study Time (hours)")
    plt.ylabel("Sleep Duration (hours)")
    plt.grid(alpha=0.25)
    plt.tight_layout()
    plt.savefig(f"{output_folder}/4_scatter_study_vs_sleep.png", dpi=300)
    plt.show()

    if len(scatter_df) >= 2:
        correlation = scatter_df[study_col].corr(scatter_df[sleep_col])

        print("\nVisualization 4 observation:")
        print(f"Correlation between study time and sleep duration: "
              f"{correlation:.2f}")

        if correlation < -0.3:
            print("The data shows a negative relationship: students who "
                  "study more tend to report less sleep.")
        elif correlation > 0.3:
            print("The data shows a positive relationship: students who "
                  "study more also tend to report more sleep.")
        else:
            print("The relationship between study time and sleep duration "
                  "appears weak in this dataset.")


# -----------------------------
# 12. VISUALIZATION 5
# BOX PLOT – SCREEN TIME
# -----------------------------
if screen_col is not None:
    screen_data = df[screen_col].dropna()

    plt.figure(figsize=(8, 6))
    plt.boxplot(screen_data, vert=True)
    plt.title("Box Plot of Daily Screen Time")
    plt.ylabel("Daily Screen Time (hours)")
    plt.tight_layout()
    plt.savefig(f"{output_folder}/5_box_plot_screen_time.png", dpi=300)
    plt.show()

    print("\nVisualization 5 observation:")
    print("The box plot can be used to identify unusually high or low "
          "screen-time values (potential outliers).")


# -----------------------------
# 13. ADDITIONAL DESCRIPTIVE STATISTICS
# -----------------------------
print("\n================================")
print("DESCRIPTIVE STATISTICS")
print("================================")

numeric_cols = [
    col for col in [
        screen_col,
        social_col,
        sleep_col,
        study_col,
        commute_col,
        coffee_col
    ]
    if col is not None
]

if numeric_cols:
    print(df[numeric_cols].describe())


# -----------------------------
# 14. AUTOMATIC REPORT TEXT
# -----------------------------
report_lines = []

report_lines.append("STUDENT LIFESTYLE DATA VISUALIZATION REPORT")
report_lines.append("=" * 55)
report_lines.append("")
report_lines.append(f"Number of records: {number_of_records}")
report_lines.append(f"Number of attributes: {number_of_attributes}")
report_lines.append(f"Total missing values: {missing_values.sum()}")
report_lines.append("")

if entertainment_col is not None:
    counts = df[entertainment_col].value_counts(dropna=True)
    if len(counts):
        report_lines.append(
            f"1. Favorite Entertainment Platform: "
            f"{counts.index[0]} was the most selected platform "
            f"({counts.iloc[0]} students)."
        )

if screen_col is not None:
    screen_data = df[screen_col].dropna()
    more_than_6 = (screen_data > 6).sum()
    report_lines.append(
        f"2. Daily Screen Time: {more_than_6} student(s) "
        f"reported more than 6 hours of daily screen time."
    )

if programming_col is not None:
    language_counts = df[programming_col].value_counts(dropna=True)
    if len(language_counts):
        report_lines.append(
            f"3. Preferred Programming Language: "
            f"{language_counts.index[0]} had the largest share."
        )

if study_col is not None and sleep_col is not None:
    scatter_df = df[[study_col, sleep_col]].dropna()
    if len(scatter_df) >= 2:
        correlation = scatter_df[study_col].corr(scatter_df[sleep_col])
        report_lines.append(
            f"4. Study Time vs Sleep Time: The correlation was "
            f"{correlation:.2f}. This describes the strength and direction "
            f"of the linear relationship in this class dataset."
        )

if screen_col is not None:
    report_lines.append(
        "5. Box Plot: The box plot shows the median, spread and possible "
        "extreme screen-time observations."
    )

report_lines.extend([
    "",
    "INSIGHT QUESTIONS",
    "1. Most surprising finding: Complete this after reviewing all five charts.",
    "2. Easiest visualization: Record the chart that was easiest for the class to read.",
    "3. Best communication: Explain which chart communicated its main question most clearly.",
    "4. Recommendations: Use only recommendations supported by the collected data.",
    "5. Unexpected pattern: Mention any unusual cluster, gap, trend or outlier visible in the charts.",
    "",
    "CONCLUSION",
    "The visualizations summarize patterns in student lifestyle data. "
    "The conclusions should be based on the actual class responses rather than assumptions."
])

with open("one_page_report_text.txt", "w", encoding="utf-8") as f:
    f.write("\n".join(report_lines))

print("\n================================")
print("ASSIGNMENT FILES CREATED")
print("================================")
print("cleaned_student_lifestyle_data.csv")
print("charts/1_bar_chart_entertainment_platform.png")
print("charts/2_histogram_screen_time.png")
print("charts/3_pie_chart_programming_language.png")
print("charts/4_scatter_study_vs_sleep.png")
print("charts/5_box_plot_screen_time.png")
print("one_page_report_text.txt")
print("\nNext step: replace student_lifestyle_data.csv with your actual class dataset and run this script.")
