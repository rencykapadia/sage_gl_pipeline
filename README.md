# GL Data Pipeline – runbook

Implements *GL Data Pipeline – Plan for Review*: pull the GL from Sage Intacct, map it with the current
`Master_vN` sheet of `GL Mapping Master.xlsx`, check it, publish `GL_Mapped.csv` and reports.
The code holds no mapping of its own.

## Folder structure

```
gl_pipeline/                          code – built into the container image
├── Dockerfile
├── .dockerignore
├── requirements.txt
├── config.py                         settings; data paths point to /data
├── storage.py                        reads/writes the mapping workbook and published files (local now, SharePoint later)
├── sage.py                           pulls GL from Sage
├── mapping.py                        reads GL Mapping Master, mapping checks, fills its Changes sheet
├── mapper.py                         maps GL rows, checks results, compares pulls
├── rawio.py                          reads raw CSVs, finds pulls
├── publish.py                        writes GL_Mapped, Exceptions, Changes, RunLog
├── notify.py                         sends the run summary email with Exceptions.xlsx attached
├── pipeline.py                       main command: run / check-only / rebuild; logs to container output
├── README.md
└── data/                             mounted into the container as /data (see below)

data/  →  /data/                      mounted volume
├── GL Mapping Master.xlsx            Glenn edits; the script reads it and fills its Changes sheet
├── staging/                          pull in progress, emptied after each pull
├── raw/<Pull ID>/Jan26.csv …         one folder per pull, kept 24 months
└── published/
    ├── GL_Mapped.csv                 replaced each successful run – read by the 3 workbooks
    ├── Exceptions.xlsx               replaced each run
    ├── Changes.xlsx                  replaced each successful run
    └── RunLog.csv                    one line appended per run
```

## Build and run

```
docker build -t gl-pipeline .
docker run --rm -v "$(pwd)/data:/data" gl-pipeline                       # run (open months)
docker run --rm -v "$(pwd)/data:/data" gl-pipeline run --months Oct26
docker run --rm -v "$(pwd)/data:/data" gl-pipeline check-only --version v3
docker run --rm -v "$(pwd)/data:/data" gl-pipeline rebuild --month Oct26 --pull-id 2026-12-07T1812 --version v2
docker run --rm -v "$(pwd)/data:/data" -v /path/to/csvs:/csvs gl-pipeline run --from-dir /csvs --allow-draft --version v2
```

Put `GL Mapping Master.xlsx` (that exact name) in `data/` first. The script never creates it.
Without Docker, `python pipeline.py run` uses the same `data/` folder. In Azure, mount an Azure Files share at /data instead.

**Key Vault inside the container.** `DefaultAzureCredential` uses the container's managed identity in Azure
(Container Apps job), or `AZURE_CLIENT_ID`, `AZURE_TENANT_ID`, `AZURE_CLIENT_SECRET` passed with `-e` when run
elsewhere. That identity needs Get on the secrets `sage-sender-password`, `sage-user-password` and
`Mail-Service-Password`.

**Schedule.** Run the image as a scheduled job (for example an Azure Container Apps job with a cron trigger,
`0 6 * * *`). Nothing in the image schedules itself.

**Environment variables** (all optional): `GL_PIPELINE_DIR` (/data in the container, data/ outside it), `GL_MAPPING_WORKBOOK`
(another path for the mapping file), `GL_STORAGE` (local), `GL_RUN_BY` (name in RunLog's Who column).

**Email.** Set in config.py: `EMAIL_FROM`, `recipients`, `SMTP_HOST`/`SMTP_PORT` (Gmail, 587). The password is
the Key Vault secret `Mail-Service-Password` (a Gmail app password for EMAIL_FROM). Dates and times in the
email, Pull ID and RunLog use `REPORT_TIMEZONE` (America/Phoenix).

## What one run does

1. Reads the Sage passwords from Key Vault.
2. Pulls the open months (LOCK_BEFORE in config.py up to last month) into staging/, then moves them to
   raw/<Pull ID>/ only if every month succeeded.
3. Compares each month with its previous pull (rows, revenue, COGS, opex, net; CHANGED above 10,000).
4. Loads the current version (Version sheet, "Current version") and its Master_vN sheet.
5. Checks the mapping; stops on any error.
6. Maps every GL row: Location row → store fields; context from the location type
   (Retail → Retail; Grow, Lab, Production → Grow; Corporate, Real estate, Holding, TBD location → Corp);
   Account rows → Retail line, Grow line, Production class. Fields that cannot be filled show **MISSING**.
7. Checks the result: totals equal raw to the cent per month and location; no empty month.
8. Publishes GL_Mapped.csv, Exceptions.xlsx, Changes.xlsx (each written in full, then swapped in).
   On the first run with a newly approved version it adds that version's changes to the workbook's
   Changes sheet and protects the previous Master sheet.
9. Appends one line to RunLog.csv and sends one summary email to `recipients`: status, Pull ID, months,
   mapping version, rows published, months that moved, every unmapped item and failed check, with this
   run's Exceptions.xlsx attached. A failed pull, unreadable or unapproved mapping sends the email without
   an attachment (there is no new report).

Exit codes: 0 ok · 1 unexpected · 2 mapping failed checks · 3 result check failed · 4 pull failed · 5 not approved.
On any non-zero code nothing new is published and the last good GL_Mapped.csv stays.

## What stops a run

- Mapping version not Active (unless `--allow-draft`); its Master sheet missing; headers not on row 2.
- Duplicate Row type + Key + Context; an account without its Account row; an unknown Status.
- A red `** MISSING **` or unsettled amber cell in a needed field of a Mapped row (set
  `MISSING_BLOCKS_PUBLISH = False` in config.py to publish those rows as **MISSING** instead, for testing).
- A value not on Lists; one forecast tab mapped from two GL codes.
- An empty month; mapped totals not equal to raw; row counts not matching.

## Moving to SharePoint later

Add a SharePoint class to `storage.py` with the same four methods (`mapping_workbook`, `save_mapping_workbook`,
`write`, `append_line`, `read_bytes`, `location`) using Microsoft Graph, register it in `_BACKENDS`, and set `GL_STORAGE=sharepoint`.
No other file changes. Raw pulls stay on the /data volume.

## Not built yet

- Changes.xlsx comparison against the **approved baseline**: the plan names it but does not say how a
  baseline is approved.
