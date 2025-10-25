# Lab Report Generator

A Python desktop application for merging multiple lab test templates into a single report document.

## Features

- **Easy Test Selection**: Checkbox interface to select multiple tests
- **Patient Management**: Enter patient name for file naming
- **Template Merging**: Automatically merges selected Word document templates
- **Format Preservation**: Maintains original formatting from templates
- **Auto File Naming**: Generates files with patient name and timestamp
- **Reports Folder**: Easy access to generated reports

## Installation

1. Install Python 3.7 or higher
2. Install required packages:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. Run the application:

   ```bash
   python main.py
   ```

2. Enter patient name
3. Select the tests you want to include in the report
4. Click "Generate Report"
5. The merged report will be saved in the `reports` folder

## Available Tests

The application includes templates for:

- CBC, Blood Group, Widal, SGPT, SGOT
- Blood Sugar, Blood Urea, Creatinine
- Cholesterol, Lipid Profile, LFT
- Kidney Function, HbA1c, Haemoglobin
- ESR, CRP, ASO, RA Factor
- VDRL, HBsAg, HIV, Dengue, Malaria
- Pregnancy Test, Urine Tests
- And many more...

## File Structure

```
├── main.py              # Main application
├── requirements.txt     # Python dependencies
├── templates/          # Word document templates
└── reports/           # Generated reports
```

## Notes

- Make sure all template files are in the `templates` folder
- Generated reports are saved with timestamp for easy identification
- The application preserves all formatting from original templates
