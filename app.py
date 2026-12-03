import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import io
import os

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table,
    TableStyle, Image as PDFImage
)

from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows


# PAGE CONFIGURATION
st.set_page_config(
    page_title="Data Detective",
    page_icon="🔍",
    layout="wide"
)

# CUSTOM STYLING
st.markdown("""
<style>
.main {
    background-color: #f5f7fb;
}
h1 {
    color: #172554;
}
</style>
""", unsafe_allow_html=True)


# HEADER
st.title("Data Detective")
st.subheader("Your Smart Data Analysis Assistant")

st.write(
    "Upload your CSV dataset and discover hidden data "
    "problems through automated analysis."
)

st.divider()

st.sidebar.title("Data Detective")
st.sidebar.write("Explore your dataset")


# HELPER: CREATE GRAPHS
def create_graphs(numeric_df):

    graph_images = {}

    for column in numeric_df.columns[:6]:

        fig, ax = plt.subplots(figsize=(7, 4))

        numeric_df[column].dropna().plot(
            kind="hist",
            bins=20,
            ax=ax
        )

        ax.set_title(f"Distribution of {column}")
        ax.set_xlabel(column)
        ax.set_ylabel("Frequency")

        plt.tight_layout()

        image_buffer = io.BytesIO()
        fig.savefig(
            image_buffer,
            format="png",
            dpi=120,
            bbox_inches="tight"
        )

        image_buffer.seek(0)
        graph_images[column] = image_buffer

        plt.close(fig)

    return graph_images


# HELPER: CREATE PDF
def create_pdf(df, missing_data, duplicates,
               outlier_df, numeric_df, graph_images):

    buffer = io.BytesIO()

    document = SimpleDocTemplate(
        buffer,
        pagesize=A4
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(
        Paragraph("DATA DETECTIVE - ANALYSIS REPORT",
                  styles["Title"])
    )

    elements.append(Spacer(1, 20))

    elements.append(
        Paragraph("1. Dataset Overview", styles["Heading2"])
    )

    overview = [
        ["Metric", "Value"],
        ["Total Rows", str(df.shape[0])],
        ["Total Columns", str(df.shape[1])],
        ["Duplicate Rows", str(len(duplicates))],
        ["Total Missing Values", str(int(df.isnull().sum().sum()))]
    ]

    table = Table(overview)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 1, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 7)
    ]))

    elements.append(table)
    elements.append(Spacer(1, 20))

    elements.append(
        Paragraph("2. Missing Values", styles["Heading2"])
    )

    missing_table = [
        ["Column", "Missing Values"]
    ] + missing_data.values.tolist()

    table = Table(missing_table)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightblue),
        ("GRID", (0, 0), (-1, -1), 1, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 6)
    ]))

    elements.append(table)
    elements.append(Spacer(1, 20))

    elements.append(
        Paragraph("3. Duplicate Detection", styles["Heading2"])
    )

    elements.append(
        Paragraph(
            f"Total Duplicate Records: {len(duplicates)}",
            styles["Normal"]
        )
    )

    elements.append(Spacer(1, 15))

    elements.append(
        Paragraph("4. Statistical Analysis", styles["Heading2"])
    )

    if not numeric_df.empty:

        stats = numeric_df.describe().round(2)

        stats_data = [
            ["Statistic"] + stats.columns.tolist()
        ]

        for index, row in stats.iterrows():
            stats_data.append(
                [index] + [str(value) for value in row.tolist()]
            )

        table = Table(stats_data, repeatRows=1)

        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("FONTSIZE", (0, 0), (-1, -1), 7)
        ]))

        elements.append(table)

    else:
        elements.append(
            Paragraph("No numerical columns available.",
                      styles["Normal"])
        )

    elements.append(Spacer(1, 20))

    elements.append(
        Paragraph("5. Outlier Detection", styles["Heading2"])
    )

    if not outlier_df.empty:

        outlier_table = [
            outlier_df.columns.tolist()
        ] + outlier_df.values.tolist()

        table = Table(outlier_table)

        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightblue),
            ("GRID", (0, 0), (-1, -1), 1, colors.grey),
            ("PADDING", (0, 0), (-1, -1), 6)
        ]))

        elements.append(table)

    else:
        elements.append(
            Paragraph("No numerical columns available.",
                      styles["Normal"])
        )

    elements.append(Spacer(1, 20))

    elements.append(
        Paragraph("6. Data Visualization", styles["Heading2"])
    )

    for column, graph in graph_images.items():

        elements.append(
            Paragraph(
                f"Distribution of {column}",
                styles["Heading3"]
            )
        )

        graph.seek(0)

        elements.append(
            PDFImage(graph, width=400, height=230)
        )

        elements.append(Spacer(1, 15))

    document.build(elements)

    buffer.seek(0)
    return buffer.getvalue()


# HELPER: CREATE EXCEL
def create_excel(df, missing_data, duplicates,
                 numeric_df, outlier_df, graph_images):

    buffer = io.BytesIO()

    workbook = Workbook()

    # OVERVIEW SHEET
    sheet = workbook.active
    sheet.title = "Overview"

    overview = [
        ["DATA DETECTIVE REPORT"],
        ["Total Rows", df.shape[0]],
        ["Total Columns", df.shape[1]],
        ["Missing Values", int(df.isnull().sum().sum())],
        ["Duplicate Rows", len(duplicates)]
    ]

    for row in overview:
        sheet.append(row)

    # MISSING VALUES SHEET
    missing_sheet = workbook.create_sheet("Missing Values")

    for row in dataframe_to_rows(
        missing_data,
        index=False,
        header=True
    ):
        missing_sheet.append(row)

    # DUPLICATES SHEET
    duplicate_sheet = workbook.create_sheet("Duplicates")

    if duplicates.empty:
        duplicate_sheet.append(["No duplicate records found"])
    else:
        for row in dataframe_to_rows(
            duplicates,
            index=False,
            header=True
        ):
            duplicate_sheet.append(row)

    # STATISTICS SHEET
    stats_sheet = workbook.create_sheet("Statistics")

    if not numeric_df.empty:

        stats = numeric_df.describe().round(2)

        stats_sheet.append(["Statistic"] + stats.columns.tolist())

        for index, row in stats.iterrows():
            stats_sheet.append(
                [index] + row.tolist()
            )

    else:
        stats_sheet.append(["No numerical columns available"])

    # OUTLIERS SHEET
    outlier_sheet = workbook.create_sheet("Outliers")

    if not outlier_df.empty:
        for row in dataframe_to_rows(
            outlier_df,
            index=False,
            header=True
        ):
            outlier_sheet.append(row)
    else:
        outlier_sheet.append(["No numerical columns available"])

    # ORIGINAL DATASET SHEET
    dataset_sheet = workbook.create_sheet("Dataset")

    for row in dataframe_to_rows(
        df,
        index=False,
        header=True
    ):
        dataset_sheet.append(row)

    # GRAPH SHEET
    graph_sheet = workbook.create_sheet("Data Visualization")

    graph_sheet.append(["DATA VISUALIZATION GRAPHS"])

    row_position = 3

    for column, graph in graph_images.items():

        graph.seek(0)

        image = ExcelImage(graph)
        image.width = 600
        image.height = 330

        graph_sheet.cell(
            row=row_position,
            column=1,
            value=f"Distribution of {column}"
        )

        graph_sheet.add_image(
            image,
            f"A{row_position + 1}"
        )

        row_position += 20

    # STYLE HEADERS
    for ws in workbook.worksheets:

        for cell in ws[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = PatternFill(
                start_color="17365D",
                end_color="17365D",
                fill_type="solid"
            )

        ws.freeze_panes = "A2"

    workbook.save(buffer)

    buffer.seek(0)

    return buffer.getvalue()


# CSV UPLOAD
uploaded_file = st.file_uploader(
    "Upload your CSV Dataset",
    type=["csv"]
)


if uploaded_file is not None:

    try:

        df = pd.read_csv(uploaded_file)

        st.success("Dataset uploaded successfully!")

        # DATASET OVERVIEW
        st.header("1. Dataset Overview")

        col1, col2, col3 = st.columns(3)

        with col1:
            st.metric("Total Rows", df.shape[0])

        with col2:
            st.metric("Total Columns", df.shape[1])

        with col3:
            st.metric("Duplicate Rows", df.duplicated().sum())

        st.subheader("Dataset Preview")

        st.dataframe(
            df.head(10),
            use_container_width=True
        )

        # MISSING VALUES
        st.header("2. Missing Values Detection")

        missing = df.isnull().sum()

        missing_data = pd.DataFrame({
            "Column": missing.index,
            "Missing Values": missing.values
        })

        total_missing = int(missing.sum())

        st.dataframe(
            missing_data,
            use_container_width=True
        )

        st.metric("Total Missing Values", total_missing)

        # DUPLICATE DETECTION
        st.header("3. Duplicate Detection")

        duplicates = df[df.duplicated()]

        st.metric("Duplicate Records", len(duplicates))

        if not duplicates.empty:
            st.dataframe(duplicates)
        else:
            st.info("No duplicate records found.")

        # STATISTICAL ANALYSIS
        st.header("4. Statistical Analysis")

        numeric_df = df.select_dtypes(include="number")

        if not numeric_df.empty:

            st.dataframe(
                numeric_df.describe(),
                use_container_width=True
            )

        else:
            st.info("No numerical columns available.")

        # OUTLIER DETECTION
        st.header("5. Outlier Detection")

        outlier_results = []

        if not numeric_df.empty:

            for column in numeric_df.columns:

                Q1 = numeric_df[column].quantile(0.25)
                Q3 = numeric_df[column].quantile(0.75)

                IQR = Q3 - Q1

                lower = Q1 - 1.5 * IQR
                upper = Q3 + 1.5 * IQR

                count = (
                    (numeric_df[column] < lower) |
                    (numeric_df[column] > upper)
                ).sum()

                outlier_results.append({
                    "Column": column,
                    "Outliers": int(count)
                })

        outlier_df = pd.DataFrame(
            outlier_results,
            columns=["Column", "Outliers"]
        )

        if not outlier_df.empty:
            st.dataframe(outlier_df)
        else:
            st.info("No numerical columns for outlier detection.")

        # DATA VISUALIZATION
        st.header("6. Data Visualization")

        if not numeric_df.empty:

            selected_column = st.selectbox(
                "Select a column to visualize",
                numeric_df.columns
            )

            fig, ax = plt.subplots()

            numeric_df[selected_column].dropna().plot(
                kind="hist",
                bins=20,
                ax=ax
            )

            ax.set_title(f"Distribution of {selected_column}")
            ax.set_xlabel(selected_column)
            ax.set_ylabel("Frequency")

            st.pyplot(fig)

            plt.close(fig)

            graph_images = create_graphs(numeric_df)

        else:
            graph_images = {}
            st.info("No numerical data available for charts.")

        # DOWNLOAD REPORTS
        st.header("7. Download Analysis Report")

        pdf_report = create_pdf(
            df,
            missing_data,
            duplicates,
            outlier_df,
            numeric_df,
            graph_images
        )

        excel_report = create_excel(
            df,
            missing_data,
            duplicates,
            numeric_df,
            outlier_df,
            graph_images
        )

        col1, col2 = st.columns(2)

        with col1:

            st.download_button(
                label="Download PDF Report",
                data=pdf_report,
                file_name="Data_Detective_Report.pdf",
                mime="application/pdf",
                use_container_width=True
            )

        with col2:

            st.download_button(
                label="Download Excel Report",
                data=excel_report,
                file_name="Data_Detective_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        st.success("Data analysis completed successfully!")

    except Exception as e:

        st.error(f"Error processing dataset: {e}")


else:

    st.info("Please upload a CSV file to start your investigation.")

    st.markdown("""
    ### Features

    - Dataset Overview
    - Missing Values Detection
    - Duplicate Detection
    - Statistical Analysis
    - Outlier Detection
    - Data Visualization
    - PDF Report with Graphs
    - Excel Report with Graphs
    """)


st.divider()

st.caption("Data Detective | Python Data Analysis Project")