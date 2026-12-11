# Admission Tracker

A small Streamlit app that builds one consolidated admission Excel file for a chosen
year, across every branch of the Orchids Eduvate ERP. It replaces the manual
"Get Report -> Total Admission -> Generate Excel -> Download" loop for each branch.

The app reads the same ERP endpoints that the Total Form Report screen uses, so it
needs no browser automation and no "Generate Excel" wait.

## What it gives you

- One table per year, with the same 28 columns as the ERP "Download excel file" output.
- Filter by Grade and by Branch Name, plus a free text search.
- Download the filtered view as `.xlsx`.
- A branch summary: applications, registrations and admissions per branch.
- Saved data per year in `data/`, so the app reloads it when the dates match.

## Year presets

| Year | Session | Default range |
| ---- | ------- | ------------- |
| 2024 | 2024-25 | 2023-06-01 to 2024-12-31 |
| 2025 | 2025-26 | 2024-06-01 to 2025-12-31 |
| 2026 | 2026-27 | 2025-06-01 to 2026-12-31 |
| 2027 | 2027-28 | 2026-06-01 to today |

You can change the start and end date before you fetch.

## Setup

```bash
pip install -r requirements.txt
```

Set your ERP login as environment variables (do not commit them):

```bash
export ERP_USERNAME=your_erp_id
export ERP_PASSWORD=your_password
```

On Windows, save them once with:

```bat
setx ERP_USERNAME "your_erp_id"
setx ERP_PASSWORD "your_password"
```

Start the app:

```bash
streamlit run app.py
```

Then: press **Connect**, pick a year, press **Fetch consolidated data**, choose the
filters, and press **Download Excel (filtered)**.

A full year takes about 1 to 3 minutes, because it reads every branch. The result is
saved in `data/`, so the next run is instant.

## Deploy on Streamlit Community Cloud

1. Sign in at <https://share.streamlit.io> with the GitHub account that owns this repo.
   Allow it to read private repositories when it asks.
2. Press **Create app**, then **Deploy a public app from GitHub** (the same form works
   for a private repo).
3. Fill in:
   - Repository: `rahmankhan2241/admission-tracker`
   - Branch: `main`
   - Main file path: `app.py`
4. Open **Advanced settings -> Secrets** and paste:

   ```toml
   ERP_USERNAME = "your_erp_id"
   ERP_PASSWORD = "your_password"
   ```

5. Press **Deploy**. The app is ready in about two minutes at
   `https://<app-name>.streamlit.io`.

The app reads the login from secrets first, then from the environment, so the same
code runs on your PC and on the cloud.

Notes for the cloud run:

- The server has no saved data, so the first fetch of a year takes 1 to 3 minutes.
  The container is wiped when it restarts, so `data/` does not last.
- The app must reach the ERP from the cloud. If the login fails there, the ERP is
  probably blocking outside requests.
- A public app URL can be opened by anyone who has the link. Keep the repo private,
  and use the app settings to limit who can see it.

## Notes

- `Created At` is built from the ERP system entry date, because the report has no
  separate created timestamp field.
- Amounts show as whole numbers when they are whole (`500`, not `500.0`).
- `data/` holds student details. It stays out of git on purpose.
