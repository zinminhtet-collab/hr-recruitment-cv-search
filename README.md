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
  02_Employee_Data/ManpowerList-MasterData-ZHTE-MERGED-FINAL.xlsx
  04_Recruitment/CV_Received/<CV files>
  04_Recruitment/JD_JR_All_Positions/<position JD/JR files>
  04_Recruitment/Marathon - All Position JD JR Master - ZMH - Finance Manager Updated.docx
```

You can set `MARATHON_MYANMAR_ROOT` in PowerShell before running the script to skip the prompt.

## What the dashboard does

- Shows current vacancy posts, position counts, and the existing QR codes embedded in the latest all-position JD/JR master.
- Lists all position JD/JR files and the current vacancy and consolidated master documents for download.
- Reads PDF, DOCX, and RTF CV text, and lists JPG/PNG CVs using their filename or a manually checked name. Images are not OCR-processed.
- Matches candidate names against the `Employment Master` sheet, ignores common Myanmar honorifics, uses role context to flag duplicate-name records for review, and includes files in both `CV` and `CV_Received`.
- Reads only employee ID, English/Myanmar name, status, designation, department, location, joined date, and exit date from the master workbook.
- Watches the CV folders, Employee Master, vacancy/QR master, and JD/JR folder every 20 seconds while the app is open; a changed source triggers a full dashboard refresh.
- Adds a public CV/intake tab with Position and Location filters from Recruitment/data.csv and tracking CV.xlsx. It shows links, source, date, review status, and contact status without scraping social platforms.
- Adds a Sourcing sources tab driven by `sourcing_sources.json`, so HR can open job groups and pages (for example a LinkedIn group) and see how many CVs each position folder already holds.
- Adds a private Interview Pass tab driven by `04_Recruitment/interview_pass_list.json`. It displays only the candidates selected in that local file, their parsed CV details, and CV downloads; candidates without a CV remain listed as pending.
- Keeps CV and employee data on this computer. The app does not upload or persist parsed candidate records.

The Interview Pass configuration is stored in the local Dropbox data folder, not in this Git repository. Use paths relative to `Marathon Myanmar` in its `cv_files` arrays. JPG/PNG CVs are previewed but not OCR-processed, so review their contents directly.

## Sourcing sources

`Sourcing sources` in the dashboard is driven by `sourcing_sources.json` in this folder. Each entry needs a `name` and `url`; `platform`, `note`, and `positions` are optional. When `positions` lists CV folder names, the tab shows how many CV files each folder already holds.

The LinkedIn group `https://www.linkedin.com/groups/40992319/` is pre-configured. It is a members-only group, so the dashboard only opens it in your signed-in browser; it does not read, scrape, or store anything from LinkedIn. Ask interested members to send their CV with consent, then save each file into `CV/<position folder>/` so the dashboard picks it up. Do not copy profile details into the tracker.

Before a group post is opened or published, the `Sourcing sources` tab requires an explicit approval of the exact draft. The local approval queue is stored in `.linkedin_post_approval.json` and is ignored by Git. The dashboard never posts automatically and never bypasses the approval state.

Candidate consent is confirmed only in the `Public CV data` tab with the exact candidate record and the HR confirmer name. Unconfirmed records remain `Not confirmed`; only records marked `Consent confirmed` should be treated as consent-based candidate intake. The local audit trail is stored in `.candidate_consent.json`.

The `LinkedIn` tab also creates a once-per-day queue for each open position. It opens LinkedIn people searches but does not scrape profiles or send Connect/Invite requests automatically. HR must enter the exact LinkedIn profile URL, approve the candidate, perform the action manually, and log it locally in `.linkedin_daily_sourcing.json`.

ZIP and other unsupported files are listed in the dashboard. Vacancy counts use the latest consolidated JD/JR master available in the Dropbox folder (prepared 4 December 2026); they are only as current as that source file. A name match shows an employee record, but does not prove that the matched CV caused the hire. HR should verify matched and duplicate-name rows before treating them as confirmed hiring outcomes.
