ServiceNow Ticket Trends
A lightweight desktop app to analyze ServiceNow export files, categorize freeform text using regex templates, and export trend analysis and augmented datasets.

**Overview**
ServiceNow Ticket Trends loads CSV or Excel exports from ServiceNow, applies user-defined regular expression templates to text fields (short description, description, close notes, work notes), produces time and categorical trend summaries, and exports analysis and augmented data for further reporting.

**Key Features**
Auto column mapping with smart detection for common ServiceNow column names.
Regex based categorization per text field with a live templates editor and history.
Trend analysis by day, week, and month plus breakdowns by state, priority, and assignment group.
Augmented export that appends category columns to the original dataset and sanitizes values for Excel/CSV.
Interactive preview table with filtering and sorting for quick inspection.
Dark theme support via qdarktheme or built-in Fusion dark palette.

**Requirements**
Python 3.8+
Pandas
PySide6
openpyxl (for Excel export)
Optional: qdarktheme for automatic dark theme
Install core dependencies with pip:

**bash
pip install pandas PySide6 openpyxl
Optional theme:**

**bash
pip install qdarktheme
Installation
Clone or download this repository.**

Place logo.ico next to the script or update LOGO_PATH in the script.

**Ensure the Python dependencies are installed**.

**Run the app:**

bash
python servicenow_trends.py
Replace the filename if you saved the script under a different name.

**Quick Start**

Open the app and drag & drop a ServiceNow CSV/XLSX file into the upload area or click to select a file.
The app will attempt to auto-detect common columns and populate the column mapping fields. Adjust mappings if needed.
Edit or load regex templates from the Templates tab. Templates are stored in regex_templates.json.
Click Analyze to apply templates and compute trends. Results appear in the Trends tab with interactive previews.
Use the Export tab to save analysis to Excel and to export the original data augmented with category columns.

**Templates Editor**
Templates are JSON objects keyed by text field: short_description, description, close_notes, work_notes.

**Structure example:**

json
{
  "short_description": {
    "Login Issues": ["login failed", "cannot sign in", "password expired"],
    "Network": ["vpn", "network down"]
  },
  "description": { },
  "close_notes": { },
  "work_notes": { }
}
Save templates adds a timestamped snapshot to history.

Double-click a history item to revert to that snapshot. Reverts are recorded in history.

**Exporting**
Analysis export writes each non-empty analysis table to a separate Excel sheet with sanitized, unique sheet names.
Augmented export appends category_ prefixed columns for each text field to the original dataset and sanitizes cell values for Excel compatibility.
For very large augmented exports (≥ 100,000 rows) the app prefers CSV output to avoid Excel limits.

**Tips and Troubleshooting**
If regex compilation fails for a pattern, the editor will fall back to an escaped-safe compilation for that label.
If a text field is not mapped, the app will attempt to auto-detect common column names.
If Excel export fails due to file locks, try closing the target file or choose a different path. The app attempts a safe temporary-file write and move.
For encoding issues when loading CSVs, the loader tries UTF-8, then CP1252, then ISO-8859-1.
If the UI looks off on your platform, ensure PySide6 is up to date and try running without qdarktheme to use the built-in Fusion dark palette.

**Development Notes**
Templates are cached for performance; editing templates clears the compiled cache.
Sheet names are sanitized and truncated to comply with Excel limits.
Cell values are sanitized to remove control characters and trimmed to Excel cell length limits.
The app uses a preview limit (UI_PREVIEW_ROWS) to keep the interactive table responsive.

**Contributing**
Contributions are welcome. Suggested workflow:

**Fork the repository.**
Create a feature branch.
Open a pull request with a clear description and tests where applicable.
Please follow existing code style and include docstrings for new functions.

**Contact**
For questions or issues, open an issue in this repository with a reproducible example and sample data where possible.
