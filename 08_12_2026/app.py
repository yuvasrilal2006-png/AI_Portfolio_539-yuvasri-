import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Load the timesheet dataset
# 1. LOAD DATASET
df = pd.read_csv("data/timesheets.csv")

# Display the first 5 records
print(df.head())
print(df.shape)
print(df.columns)
# 2. DATA VALIDATION
print("\nMissing Values:")
print(df.isnull().sum())
print("\nDuplicate Records:")
print(df.duplicated().sum())
print("\nUnique Projects:")
print(df["project"].unique())
print("\nTotal Unique Employees:")
print(df["employee"].nunique())
print("\nTotal Working Hours:")
print(df["hours"].sum())
# 3. EMPLOYEE AND PROJECT ANALYSIS
print("\nEmployee-wise Working Hours:")

employee_hours = df.groupby("employee")["hours"].sum()

print(employee_hours)
print("\nProject-wise Working Hours:")

project_hours = df.groupby("project")["hours"].sum()

print(project_hours)
print("\nProject-wise Budget Hours:")

project_budget = df.groupby("project")["budget_hours"].max()

print(project_budget)
# 4. PROJECT BUDGET ANALYSIS
print("\nProject Budget Comparison:")

comparison = df.groupby("project").agg(
    actual_hours=("hours", "sum"),
    budget_hours=("budget_hours", "max")
)

print(comparison)
comparison["status"] = comparison.apply(
    lambda row: "Budget Not Set" if row["budget_hours"] <= 0
    else "Over Budget" if row["actual_hours"] > row["budget_hours"]
    else "Within Budget",
    axis=1
)

print("\nProject Status:")
print(comparison)
comparison["budget_utilisation"] = (
    comparison["actual_hours"] /
    comparison["budget_hours"].replace(0, float("nan"))
) * 100
comparison["budget_utilisation"] = comparison["budget_utilisation"].round(2).astype("object")

comparison["budget_utilisation"] = comparison["budget_utilisation"].where(
    comparison["budget_utilisation"].notna(),
    "Not Available"
)
comparison["budget_utilisation"] = (
    comparison["actual_hours"] /
    comparison["budget_hours"].replace(0, float("nan"))
) * 100

comparison["budget_utilisation"] = (
    comparison["budget_utilisation"]
    .round(2)
    .astype("object")
)

comparison["budget_utilisation"] = (
    comparison["budget_utilisation"].where(
        comparison["budget_utilisation"].notna(),
        "Not Available"
    )
)
# 5. BUDGET UTILISATION ANALYSIS
print("\nBudget Utilisation:")
print(comparison)
valid_projects = comparison[
    comparison["budget_hours"] > 0
].copy()

valid_projects["budget_utilisation"] = pd.to_numeric(
    valid_projects["budget_utilisation"]
)

highest = valid_projects["budget_utilisation"].idxmax()
lowest = valid_projects["budget_utilisation"].idxmin()

print("\nHighest Budget Utilisation:")
print(highest)

print("\nLowest Budget Utilisation:")
print(lowest)
# 6. PROJECT SUMMARY
print("\n========== TIMESHEET PROJECT SUMMARY ==========")

print("Total Projects:", comparison.shape[0])

print("Projects Over Budget:",
      (comparison["status"] == "Over Budget").sum())

print("Projects Within Budget:",
      (comparison["status"] == "Within Budget").sum())

print("Projects Without Budget:",
      (comparison["status"] == "Budget Not Set").sum())

print("Total Working Hours:", df["hours"].sum())

print("Highest Budget Utilisation:", highest)
print("Lowest Budget Utilisation:", lowest)

print("===============================================")
import matplotlib.pyplot as plt
# 7. DATA VISUALISATION 
plt.figure(figsize=(14, 7))

comparison[["actual_hours", "budget_hours"]].plot(
    kind="bar",
    figsize=(14, 7),
    color=["skyblue", "orange"],
    width=0.8
)

plt.title(
    "Project-wise Actual Hours vs Budget Hours",
    fontsize=16
)

plt.xlabel("Project Name", fontsize=12)
plt.ylabel("Working Hours", fontsize=12)

plt.xticks(rotation=45, ha="right")

plt.legend(["Actual Hours", "Budget Hours"])

plt.grid(axis="y", linestyle="--", alpha=0.5)

plt.tight_layout()
plt.show()
status_counts = comparison["status"].value_counts()

plt.figure(figsize=(8, 8))

plt.pie(
    status_counts,
    labels=status_counts.index,
    autopct="%1.1f%%",
    startangle=90
)

plt.title("Project Status Distribution")

plt.show()
# Export Project Analysis to Excel
# Create Excel Report with 3 Sheets

summary_data = {
    "Metric": [
        "Total Projects",
        "Projects Over Budget",
        "Projects Within Budget",
        "Projects Without Budget",
        "Total Working Hours",
        "Highest Budget Utilisation",
        "Lowest Budget Utilisation"
    ],
    "Value": [
        comparison.shape[0],
        (comparison["status"] == "Over Budget").sum(),
        (comparison["status"] == "Within Budget").sum(),
        (comparison["status"] == "Budget Not Set").sum(),
        df["hours"].sum(),
        highest,
        lowest
    ]
}

summary_df = pd.DataFrame(summary_data)

employee_df = employee_hours.reset_index()
employee_df.columns = ["Employee", "Total Hours"]
# 8. EXCEL REPORT GENERATION
with pd.ExcelWriter("timesheet_project_report.xlsx") as writer:

    summary_df.to_excel(
        writer, sheet_name="Project Summary", index=False
    )

    comparison.to_excel(
        writer, sheet_name="Project Details"
    )

    employee_df.to_excel(
        writer, sheet_name="Employee Hours", index=False
    )
# Format Excel Report

workbook = load_workbook("timesheet_project_report.xlsx")

green_fill = PatternFill(
    fill_type="solid",
    fgColor="008000"
)

white_font = Font(
    bold=True,
    color="FFFFFF"
)

center_alignment = Alignment(
    horizontal="center"
)

thin_border = Border(
    bottom=Side(style="thin", color="D9EAD3")
)

for sheet in workbook.worksheets:

    # Format heading row
    for cell in sheet[1]:
        cell.fill = green_fill
        cell.font = white_font
        cell.alignment = center_alignment

    # Adjust column widths
    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        sheet.column_dimensions[column_letter].width = max_length + 4

    # Add borders
    for row in sheet.iter_rows():
        for cell in row:
            cell.border = thin_border

workbook.save("timesheet_project_report.xlsx")

print("Excel formatting completed successfully!")

