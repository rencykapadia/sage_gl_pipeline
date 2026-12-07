"""
Configuration for the Sage Intacct GL Data Pipeline.

Changes from the previous version:
- Secrets are fetched from Azure Key Vault only when a Sage call needs them (get_sage_passwords),
  not at import. check-only, rebuild and tests no longer need Key Vault, and a Key Vault failure
  stops only the pull, with a logged reason, instead of exiting on import.
- Data paths come from GL_PIPELINE_DIR (/data in the container). Logging goes to the container output,
  so there is no log folder.
- Pipeline settings added: open months, change threshold, approval statuses, context rule, notices,
  storage backend.
"""
import logging
import os
from functools import lru_cache
from pathlib import Path

# Sage Intacct Settings
SENDER_ID = "jbrothers"
COMPANY_ID = "jbrothers"
USER_ID = "jbrothers"
API_URL = "https://api.intacct.com/ia/xml/xmlgw.phtml"

# Azure Key Vault
KEY_VAULT_URL = "https://jbrothers-keyvault.vault.azure.net/"
SECRET_SAGE_SENDER_PASSWORD = "sage-sender-password"
SECRET_SAGE_USER_PASSWORD = "sage-user-password"
SECRET_MAIL_SERVICE_PASSWORD = "Mail-Service-Password"   # app password of EMAIL_FROM

# Folder Paths
# In the container the data volume is mounted at /data (the Dockerfile sets GL_PIPELINE_DIR=/data);
# mount this project's data/ folder there. Run outside a container, data/ next to this file is used.
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("GL_PIPELINE_DIR", BASE_DIR / "data"))
RAW_OUTPUT_DIR = DATA_DIR / "raw"            # one folder per pull: raw/<Pull ID>/Jan26.csv ...
STAGING_DIR = DATA_DIR / "staging"           # pulls in progress; moved into raw/ only when complete
PUBLISH_DIR = DATA_DIR / "published"

# Storage for the mapping workbook and the published files (see storage.py).
# "local": files on the data volume. A "sharepoint" backend can be added to storage.py later
# without changing any other file.
STORAGE_BACKEND = os.environ.get("GL_STORAGE", "local")

# Mapping & Output File Paths
MAPPING_WORKBOOK_PATH = Path(os.environ.get("GL_MAPPING_WORKBOOK", DATA_DIR / "GL Mapping Master.xlsx"))
MAPPED_OUTPUT_FILE = PUBLISH_DIR / "GL_Mapped.csv"
EXCEPTIONS_OUTPUT_FILE = PUBLISH_DIR / "Exceptions.xlsx"
CHANGES_OUTPUT_FILE = PUBLISH_DIR / "Changes.xlsx"
RUN_LOG_FILE = PUBLISH_DIR / "RunLog.csv"

# Extraction Behavior
REQUEST_SLEEP_SECONDS = 0.5
PULL_ID_FORMAT = "%Y-%m-%dT%H%M"             # folder name of each pull, e.g. 2026-12-07T1812
EXPECTED_COLUMNS = [
    "Account ID and name",
    "Location",
    "Location name",
    "Opening balance (USD)",
    "Period balance(USD)",
    "Closing balance (USD)",
]

# Which months a run pulls by default: every month from LOCK_BEFORE up to last month.
# Months before LOCK_BEFORE (2025) are pulled only when asked for with --months.
# After the 2026 year-end close, move this to "2027-01".
LOCK_BEFORE = "2026-01"

# Pipeline Behavior
CHANGE_THRESHOLD = 10000                     # a month moving more than this is CHANGED, less is Minor change
RAW_RETENTION_MONTHS = 24                    # pulls older than this are deleted after a successful run
PUBLISHABLE_STATUSES = ["Active"]            # Version-sheet statuses a normal run may publish with
# True: any red ** MISSING ** or unsettled amber cell in a needed field stops the run (the plan's rule).
# False: those are warnings, and only the GL rows that hit them are flagged MISSING. Use False only for
# side-by-side testing before the Master is complete.
MISSING_BLOCKS_PUBLISH = True

# Which Account-row context a GL row uses, from its location's type (plan: Retail for stores,
# Grow for grow, lab and production sites, Corp for corporate).
# Real estate, Holding and TBD location are not named in the plan: Corp is assumed. Confirm with Glenn.
CONTEXT_BY_LOCATION_TYPE = {
    "Retail": "Retail",
    "Grow": "Grow",
    "Lab": "Grow",
    "Production": "Grow",
    "Corporate": "Corp",
    "Real estate": "Corp",
    "Holding": "Corp",
    "TBD location": "Corp",
}

# Run summary email (plan step 9), sent after every run with Exceptions.xlsx attached.
# The password is read from Key Vault (SECRET_MAIL_SERVICE_PASSWORD) only when the email is sent.
SMTP_HOST, SMTP_PORT = "smtp.gmail.com", 587

# credentials for email service
EMAIL_FROM = "jbrrothers3@gmail.com"

# mail ids to receive the GL pipeline summary
recipients = [
    "rencyk@jbrrothers.com",
]

# Time zone for the run date and time (email, Pull ID, RunLog); the container itself runs in UTC.
REPORT_TIMEZONE = "America/Phoenix"

MAX_ITEMS_IN_BODY = 60          # the attached Exceptions.xlsx always has the full list

log = logging.getLogger("gl_extractor")


@lru_cache(maxsize=None)
def _secret_client():
    from azure.identity import DefaultAzureCredential
    from azure.keyvault.secrets import SecretClient
    return SecretClient(vault_url=KEY_VAULT_URL, credential=DefaultAzureCredential())


@lru_cache(maxsize=None)
def get_secret(name: str) -> str:
    """Fetch one secret from Key Vault (cached for the run). Raises if it cannot be read."""
    try:
        return _secret_client().get_secret(name).value
    except Exception as exc:
        log.critical("Failed to fetch secret '%s' from Azure Key Vault: %s", name, exc)
        raise


def get_sage_passwords() -> tuple[str, str]:
    return get_secret(SECRET_SAGE_SENDER_PASSWORD), get_secret(SECRET_SAGE_USER_PASSWORD)


def get_mail_service_password() -> str:
    return get_secret(SECRET_MAIL_SERVICE_PASSWORD)
