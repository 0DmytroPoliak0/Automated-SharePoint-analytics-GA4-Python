# Automated SharePoint Analytics Reporting with GA4 and Python

Generate Google Analytics 4 Excel reports for a SharePoint intranet and upload them to a SharePoint document library. The repository includes the Python report generator, a PowerShell uploader, and a Windows batch runner for recurring jobs.

**Built with** Python, the Google Analytics Data API, pandas, openpyxl, and PowerShell.

## Workflow

1. [Generate the Excel report](generate_Report.py) from a GA4 property. The Python dependencies are "google-analytics-data", "pandas", and "openpyxl". The generator can also write optional CSV extracts.
2. [Upload the report to SharePoint](upload_To_Pulse.ps1) after configuring the destination and authentication for your own environment.
3. Review the [Windows batch runner](RunUpload.bat) if you want to chain generation and upload from Task Scheduler.

Review the defaults in each script before running the workflow. Store GA4 and SharePoint authentication settings outside the repository.

## Related projects

- [SharePoint usage analysis with GA4](https://github.com/0DmytroPoliak0/sharepoint-ga4-analysis-tools)
- [SharePoint developer toolkit and setup guide](https://github.com/0DmytroPoliak0/sharepoint-dev-workstation)
