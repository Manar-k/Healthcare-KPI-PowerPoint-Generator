# Healthcare KPI PowerPoint Generator

An automated healthcare KPI reporting tool built with **Python** and **Streamlit**. The application transforms hospital KPI data from Excel workbooks into updated PowerPoint presentations, helping streamline monthly performance reporting.

## Features

- **Excel Data Processing:** Upload Excel workbooks containing hospital KPI data.
- **Dynamic Reporting:** Select a hospital and reporting period to generate customized reports.
- **Period Comparisons:** Automatically compare current performance with the previous month and the same month in the previous year.
- **KPI Analysis:** Process KPI values, targets, and performance indicators.
- **Department Revenue Analysis:** Update department-level revenue figures in PowerPoint presentations.
- **Performance Visualizations:** Dynamically update PowerPoint charts using the latest available data.
- **Automated PowerPoint Generation:** Replace predefined placeholders with updated values and generate a downloadable presentation.
- **Execution Logs:** Display processing logs to support troubleshooting.

## Technologies Used

- Python
- Streamlit
- Pandas / OpenPyXL
- python-pptx
- Python Standard Library

## Project Structure

```text
Healthcare-KPI-PowerPoint-Generator/
│
├── app.py
├── kpi_engine.py
├── template.pptx
├── assets/
│   └── logo.png
├── requirements.txt
└── README.md
```

## How It Works

1. Upload an Excel workbook containing the hospital KPI data.
2. Select the reporting period.
3. Choose the hospital.
4. The application processes the workbook and retrieves the relevant KPI values.
5. The reporting engine updates the PowerPoint template, including text, tables, and charts.
6. Download the generated PowerPoint presentation.

## Installation and Setup

Clone the repository:

```bash
git clone https://github.com/YOUR-USERNAME/YOUR-REPOSITORY.git
cd YOUR-REPOSITORY
```

Install the required dependencies:

```bash
pip install -r requirements.txt
```

Ensure that `template.pptx` is available in the project root directory. The logo is optional.

Run the application:

```bash
streamlit run app.py
```

## Expected Excel Workbook

The application is designed to process KPI data from the following worksheets:

- `KPI Template`
- `KPI Analysis`
- `Revenue by Department`
- `Conversion OP-Diagnostics`
- `KPI Targets` (optional)

## Output

The application generates a customized PowerPoint presentation (`.pptx`) containing updated KPI figures, comparisons, department revenue information, and visualizations.
