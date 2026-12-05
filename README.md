# Marathon Myanmar Local CV Dashboard

The operational dashboard runs locally so it can read the CV, employee, and JD/JR folders on this computer. The hosted Streamlit page only explains how to start the local dashboard; it cannot read local Dropbox files.

## Start the local dashboard

In PowerShell, open this repository folder and run:

```powershell
.\start_local_hr_app.ps1
```

On first launch, enter the local `Marathon Myanmar` folder path when prompted. The script creates a local `.venv`, installs the requirements, and serves the dashboard at `127.0.0.1`.

Expected local data layout:

```text
Marathon Myanmar/
  CV/<position folders>/<CV files>
  02_Employee_Data/Employee List_HR & Admin.xlsx
  04_Recruitment/JD_JR_All_Positions/<position JD/JR files>
```

You can set `MARATHON_MYANMAR_ROOT` in PowerShell before running the script to skip the prompt.

## What the dashboard does

- Lists PDF, DOCX, and RTF CVs by their first folder under `CV`.
- Shows exact normalized-name matches against the employee list in a separate tab. Matches are a review aid and must be confirmed by HR; duplicate names are flagged as possible matches.
- Links a JD/JR file when its filename matches the position folder. Master JD/JR documents remain available for positions without an exact filename match.
- Reads only employee name, designation, department, and resignation date from the employee workbook.
- Keeps CV and employee data on this computer. The app does not upload or persist parsed candidate records.

JPG, PNG, ZIP, and other unsupported files are listed in the dashboard; they are not OCR-processed. Position folders without supported CV files still appear in the position list. No candidate ranking or hiring decision is made.

## Streamlit Community Cloud

A `streamlit_app.py` entry point is included for Streamlit Community Cloud deployment. Because the dashboard reads CV, employee, and JD/JR files from your local Marathon Myanmar Dropbox folder, it must run locally with `MARATHON_MYANMAR_ROOT` set. Streamlit Community Cloud cannot access local Dropbox files, so the cloud entry point will show a configuration error unless you run it locally.

To deploy locally:
```powershell
$env:MARATHON_MYANMAR_ROOT = "C:\Path\To\Marathon Myanmar"
streamlit run streamlit_app.py
```

