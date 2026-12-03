Data Detective – Smart Data Analysis Assistant

About the Project

Data Detective is a Python-based web application that helps users analyze datasets easily. It automatically identifies missing values, duplicate records, statistical information, and outliers. It also generates PDF and Excel reports.

Features

- Upload CSV files
- Dataset overview
- Missing values detection
- Duplicate records detection
- Statistical analysis
- Outlier detection using IQR method
- Data visualization using histograms
- Download PDF reports with graphs
- Download Excel reports

Technologies Used

- Python
- Streamlit
- Pandas
- Matplotlib
- ReportLab
- OpenPyXL

Project Structure

data-detective/
│
├── app.py
├── requirements.txt
├── sample_data/
│   └── employees.csv
├── tests/
└── .gitignore

Installation and Setup

1. Clone the repository:

git clone YOUR_GITHUB_REPOSITORY_URL

2. Open the project folder:

cd data-detective

3. Install the required packages:

pip install -r requirements.txt

4. Run the application:

streamlit run app.py

How to Use

1. Run the application.
2. Upload a CSV dataset.
3. View the dataset analysis and visualizations.
4. Download the generated PDF or Excel report.

Sample Dataset

A sample employee dataset is included in the "sample_data" folder for testing the application.

Project Purpose

This project was developed to make data analysis simple, beginner-friendly, and accessible through an interactive web application.
