import streamlit as st
import pandas as pd
from io import BytesIO
from groq import Groq

st.set_page_config(
    page_title="Timesheet AI Assistant",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Timesheet Status Reporter")
st.subheader("AI-Powered Timesheet Analysis")
uploaded_file = st.file_uploader(
    "Upload your Timesheet CSV",
    type=["csv"]
)
if uploaded_file is not None:
    df = pd.read_csv(uploaded_file)

    st.success("Timesheet uploaded successfully!")

    st.subheader("Dataset Preview")
    st.dataframe(df.head())
    st.subheader("Timesheet Overview")

    total_hours = df["hours"].sum()

    st.metric("Total Working Hours", round(total_hours, 2))
    project_hours = df.groupby("project")["hours"].sum()

    st.subheader("Project-wise Working Hours")

    st.bar_chart(project_hours)
    st.subheader("Project Budget Analysis")

    budget_analysis = df.groupby("project").agg(
        actual_hours=("hours", "sum"),
        budget_hours=("budget_hours", "max")
    )

    budget_analysis["status"] = budget_analysis.apply(
        lambda row: "Budget Not Set"
        if row["budget_hours"] == 0
        else "Over Budget"
        if row["actual_hours"] > row["budget_hours"]
        else "Within Budget",
        axis=1
    )

    st.dataframe(budget_analysis)
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        budget_analysis.to_excel(
            writer,
            index=True,
            sheet_name="Project Summary"
        )

    output.seek(0)

    st.download_button(
        label="Download Excel Report",
        data=output.getvalue(),
        file_name="timesheet_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    st.success("Excel report is ready to download!")

    st.divider()

    st.subheader("🤖 AI Timesheet Assistant")

    user_question = st.text_input(
        "Ask a question about your timesheet:"
    )

    if user_question:
        question = user_question.lower()

        if "highest" in question and "hour" in question:
            project = project_hours.idxmax()
            hours = project_hours.max()

            st.success(
                f"{project} has the highest working hours: "
                f"{hours} hours."
            )

        elif "over budget" in question:
            over_budget = budget_analysis[
                budget_analysis["status"] == "Over Budget"
            ]

            st.write("Projects over budget:")
            st.dataframe(over_budget)

        else:
            st.info(
                "I can answer questions about highest working "
                "hours and projects over budget."
            )

st.write(
    "Upload your timesheet data and explore project hours, "
    "budgets, and AI-powered insights."
)