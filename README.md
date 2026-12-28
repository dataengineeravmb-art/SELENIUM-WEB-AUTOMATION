# ERP Application Sales & Sales Return Automation

## Project Overview

This project automates the extraction and downloading of **Sales and Sales Return reports** from the GoFrugal ERP application using Python and Selenium WebDriver.

The automation eliminates repetitive manual report downloads by interacting with the GoFrugal web application, applying dynamic date filters, exporting reports into CSV format, and organizing the downloaded files into designated directories for further ETL processing and business intelligence reporting.

The solution is designed to improve operational efficiency, reduce manual intervention, and provide consistent data extraction for downstream analytics.

## Technologies Used

- **Python** – Automation and process orchestration.
- **Selenium WebDriver** – Browser automation and web interaction.
- **Pandas** – Data handling and processing.
- **PyWin32 (Win32COM)** – Microsoft Excel automation for CSV formatting.
- **Chrome WebDriver** – Browser execution.
- **WebDriver Manager** – ChromeDriver management.
- **Logging** – Execution monitoring and error tracking.
- **OS & Shutil** – File and directory management.
- **Datetime & Time** – Dynamic date selection and execution timing.

## Project Workflow

1. Initialize the automation process and logging system.
2. Identify existing Sales and Sales Return files.
3. Perform automated login to the GoFrugal ERP application.
4. Navigate to the required reports:
   - Sale – Bill Wise Item Detailed.
   - Sales Return – Item Wise Detailed.
5. Apply dynamic date filters based on the execution date and time.
6. Export reports in CSV format.
7. Monitor the download directory and identify newly downloaded files.
8. Open and re-save CSV files using Microsoft Excel automation.
9. Move Sales Return reports into their designated directory.
10. Log execution details and handle exceptions.
11. Retry the automation process automatically if an error occurs.

## Automation Architecture

```text
             GoFrugal ERP
                  |
                  v
          Selenium Automation
                  |
                  v
           Automated Login
                  |
                  v
          Report Navigation
                  |
          +-------+-------+
          |               |
          v               v
     Sales Report    Sales Return Report
          |               |
          v               v
      CSV Export       CSV Export
          |               |
          v               v
      Excel CSV        Excel CSV
      Formatting       Formatting
          |               |
          v               v
      SALES FILE     SALES RETURN FILE
          |               |
          +-------+-------+
                  |
                  v
          Organized CSV Files
                  |
                  v
          Downstream ETL Process
                  |
                  v
          SQL Database / Power BI
```

## Key Features

### 1. Dynamic Date Filtering
- Automatically identifies the current date.
- Applies date filters based on execution time.
- Handles month-start scenarios using the previous month's report option.
- Supports different reporting periods depending on execution time.

### 2. Automated Report Extraction
- Automates GoFrugal login and report navigation.
- Downloads Sales and Sales Return reports.
- Uses Selenium explicit waits to handle dynamic web elements.

### 3. Automated File Management
- Identifies newly downloaded CSV files.
- Separates Sales and Sales Return reports.
- Removes older files when the configured file retention threshold is exceeded.
- Organizes files into dedicated directories.

### 4. Legacy Environment Compatibility – Excel Automation

- Implemented Python Win32COM to automate Microsoft Excel for CSV file handling.
- Originally introduced to address CSV formatting and compatibility issues encountered in the legacy Windows Server 2019 cloud environment.
- Automatically opens and re-saves exported CSV files through Excel to maintain compatibility with the downstream data-loading process.
- Designed as a workaround for the existing infrastructure rather than a mandatory dependency for CSV processing.
- Can be replaced with native Python-based CSV processing in modern environments where the compatibility requirement no longer exists.

### 5. Error Handling & Logging
- Implements exception handling throughout the automation.
- Captures detailed error information using Python logging.
- Maintains execution logs with timestamps.
- Automatically retries failed executions up to two additional attempts.

## Project Directory Structure

```text
SALES AUTOMATION/
│
├── SALES_AUTOMATION.py
│
├── SQL/
│   ├── SALES FILE/
│   │   └── Sales Reports.csv
│   │
│   └── SALES RETURN/
│       └── Sales Return Reports.csv
│
└── LOG FILE/
    └── SALES LOGGER/
        └── SALES AUTOMATION DD-MM-YYYY.txt
```

## Prerequisites

- Python 3.x
- Google Chrome
- Microsoft Excel (Windows)
- GoFrugal ERP access
- Required Python libraries

## Installation

Install the required dependencies:

```bash
pip install selenium
pip install webdriver-manager
pip install pandas
pip install pywin32
```

## Configuration

Before executing the script, configure the following:

- GoFrugal application URL.
- ERP login credentials.
- Sales download directory.
- Sales Return download directory.
- Log file directory.

**Security Note:** Never commit actual ERP credentials, passwords, company URLs, or confidential business data to a public GitHub repository. Use environment variables or an external configuration file for sensitive information.

## Execution

Run the Python automation script:

```bash
python SALES_AUTOMATION.py
```

The script automatically initiates the extraction process, downloads the required reports, organizes the files, and generates execution logs.

## Error Handling & Reliability

The automation includes:

- Selenium explicit waits.
- Download monitoring.
- Exception tracking.
- Detailed traceback logging.
- Automatic retry mechanism.
- Browser session cleanup.

These mechanisms help improve the reliability of the automated extraction process.

## Business Benefits

- Reduces repetitive manual report downloading.
- Minimizes manual intervention in daily reporting.
- Improves consistency in report extraction.
- Provides structured CSV files for ETL processing.
- Supports automated SQL database loading.
- Enables timely business intelligence and Power BI reporting.

## Future Enhancements

- Integrate automated CSV validation.
- Implement duplicate record detection.
- Automate SQL Server / MySQL data loading.
- Replace fixed execution delays with event-driven download monitoring.
- Implement email notifications for failed executions.
- Integrate with cloud-based ETL pipelines.
- Implement centralized configuration and credential management.

## Author

**Azhar Basha**

Senior Data Analyst | Data Engineering | ETL Developer

