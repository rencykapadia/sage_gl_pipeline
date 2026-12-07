"""
Sage Intacct GL Balance Extractor
Phase 2 - Extract component for the GL Data Pipeline.

Changes from the previous version (the Sage request and parsing are unchanged):
- Default months are the open months (config.LOCK_BEFORE up to last month), not Jan-Dec of one
  year, so the month in progress and future months are never pulled. Months may span two years.
- All or nothing: months are written to staging/<Pull ID>/ and the folder is moved to raw/<Pull ID>/
  only when every month succeeded. A failed pull leaves nothing behind in raw/.
- Pull ID is YYYY-MM-DDTHHMM, as in the plan.
- Passwords come from config.get_sage_passwords() (Key Vault, read when needed).
- extract() returns (pull_id, folder) for pipeline.py; the command line still works on its own.
- The chart-of-accounts query warns if Sage says more than one page of accounts remains.
- Logging goes to standard output only (no log folder), for the container.
"""
import argparse
import calendar
import logging
import shutil
import sys
import time
from datetime import date, datetime
from pathlib import Path
from typing import Dict, Optional
from xml.sax.saxutils import escape
import xml.etree.ElementTree as ET

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

import config


def ensure_directories() -> None:
    for folder in [
        config.RAW_OUTPUT_DIR,
        config.STAGING_DIR,
        config.PUBLISH_DIR,
    ]:
        folder.mkdir(parents=True, exist_ok=True)


def setup_logging() -> logging.Logger:
    """Log to standard output only; the container platform keeps the log."""
    logger = logging.getLogger("gl_extractor")
    logger.setLevel(logging.INFO)
    for handler in logger.handlers:
        handler.close()
    logger.handlers.clear()
    logger.propagate = False

    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(message)s"
    )
    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(formatter)
    logger.addHandler(console)
    return logger


def create_http_session() -> requests.Session:
    retry_config = Retry(
        total=3,
        connect=3,
        read=3,
        status=3,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=frozenset(["POST"]),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry_config)
    session = requests.Session()
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update({"Content-Type": "application/xml"})
    return session


def get_sage_credentials(logger: logging.Logger) -> tuple[str, str]:
    sender_password, user_password = config.get_sage_passwords()
    if not sender_password or not user_password:
        logger.critical("Sage credentials loaded from Key Vault are empty.")
        raise ValueError("Missing Sage credentials in Key Vault.")
    return sender_password, user_password


def build_request_xml(
    function_xml: str,
    control_id: str,
    sender_password: str,
    user_password: str,
) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<request>
  <control>
    <senderid>{escape(config.SENDER_ID)}</senderid>
    <password>{escape(sender_password)}</password>
    <controlid>{escape(control_id)}</controlid>
    <uniqueid>false</uniqueid>
    <dtdversion>3.0</dtdversion>
  </control>
  <operation>
    <authentication>
      <login>
        <userid>{escape(config.USER_ID)}</userid>
        <companyid>{escape(config.COMPANY_ID)}</companyid>
        <password>{escape(user_password)}</password>
      </login>
    </authentication>
    <content>{function_xml}</content>
  </operation>
</request>
"""


def check_intacct_response(root: ET.Element) -> None:
    for element in root.iter():
        if element.tag.lower() == "status":
            if (element.text or "").strip().lower() == "failure":
                details = []
                for item in root.iter():
                    if item.tag.lower() in {
                        "errorno", "description", "description2",
                        "correction", "errormessage",
                    } and item.text:
                        details.append(item.text.strip())
                message = "; ".join(details) or "No error details returned."
                raise RuntimeError(f"Sage Intacct API reported failure: {message}")


def post_xml(
    session: requests.Session,
    xml_string: str,
    logger: logging.Logger,
) -> ET.Element:
    try:
        response = session.post(
            config.API_URL,
            data=xml_string.encode("utf-8"),
            timeout=(20, 180),
        )
        response.raise_for_status()
        try:
            root = ET.fromstring(response.content)
        except ET.ParseError as exc:
            raise RuntimeError("Sage returned invalid XML.") from exc
        check_intacct_response(root)
        return root
    except requests.RequestException:
        logger.exception("HTTP/network error while calling Sage Intacct.")
        raise


def find_child_text_case_insensitive(
    element: ET.Element,
    candidates: list[str],
) -> Optional[str]:
    candidate_names = {name.lower() for name in candidates}
    for child in list(element):
        if child.tag.lower() in candidate_names and child.text:
            return child.text.strip()
    return None


def extract_accounts_generic(root: ET.Element) -> Dict[str, str]:
    account_map: Dict[str, str] = {}
    name_fields = ["TITLE", "ACCTTITLE", "ACCOUNTNAME", "NAME", "ACCNAME"]

    for element in root.iter():
        account_no = find_child_text_case_insensitive(
            element, ["ACCOUNTNO"]
        )
        if account_no:
            account_name = find_child_text_case_insensitive(
                element, name_fields
            )
            if account_name:
                account_map[account_no] = account_name
    return account_map


def read_accounts_by_object(
    object_name: str,
    session: requests.Session,
    sender_password: str,
    user_password: str,
    logger: logging.Logger,
) -> Dict[str, str]:
    control_id = f"readAccounts_{object_name}"
    function_xml = f"""
<function controlid="{escape(control_id)}">
  <readByQuery>
    <object>{escape(object_name)}</object>
    <fields>*</fields>
    <query></query>
    <pagesize>1000</pagesize>
  </readByQuery>
</function>
"""
    request_xml = build_request_xml(
        function_xml, control_id, sender_password, user_password
    )
    root = post_xml(session, request_xml, logger)
    for data in root.iter("data"):
        remaining = data.get("numremaining")
        if remaining and remaining != "0":
            logger.warning(
                "%s: %s more accounts were not read (only the first page of 1000 is read). "
                "Unread accounts will show as 'Unknown'.", object_name, remaining,
            )
    return extract_accounts_generic(root)


def read_accounts_legacy_get_list(
    session: requests.Session,
    sender_password: str,
    user_password: str,
    logger: logging.Logger,
) -> Dict[str, str]:
    control_id = "getList_glaccount"
    function_xml = """
<function controlid="getList_glaccount">
  <get_list object="glaccount">
    <maxitems>1000</maxitems>
  </get_list>
</function>
"""
    request_xml = build_request_xml(
        function_xml, control_id, sender_password, user_password
    )
    return extract_accounts_generic(post_xml(session, request_xml, logger))


def get_account_map(
    session: requests.Session,
    sender_password: str,
    user_password: str,
    logger: logging.Logger,
) -> Dict[str, str]:
    for object_name in ["ACCOUNT", "GLACCOUNT"]:
        try:
            logger.info("Fetching chart of accounts using object %s.", object_name)
            account_map = read_accounts_by_object(
                object_name, session, sender_password, user_password, logger
            )
            if account_map:
                logger.info("Fetched %s account titles.", len(account_map))
                return account_map
            logger.warning("No account titles from %s; trying fallback.", object_name)
        except Exception:
            logger.warning(
                "Account query using %s failed; trying fallback.",
                object_name,
                exc_info=True,
            )

    logger.info("Trying legacy get_list account extraction.")
    account_map = read_accounts_legacy_get_list(
        session, sender_password, user_password, logger
    )
    if not account_map:
        raise RuntimeError("Account extraction returned no account titles.")
    logger.info("Fetched %s account titles using legacy get_list.", len(account_map))
    return account_map


def get_month_balances(
    year: int,
    month: int,
    account_map: Dict[str, str],
    session: requests.Session,
    sender_password: str,
    user_password: str,
    logger: logging.Logger,
) -> pd.DataFrame:
    days_in_month = calendar.monthrange(year, month)[1]
    control_id = f"getBalances_{year}{month:02d}"

    function_xml = f"""
<function controlid="{control_id}">
  <get_accountbalancesbydimensions>
    <startdate><year>{year}</year><month>{month:02d}</month><day>01</day></startdate>
    <enddate><year>{year}</year><month>{month:02d}</month><day>{days_in_month}</day></enddate>
    <groupby>location</groupby>
  </get_accountbalancesbydimensions>
</function>
"""
    request_xml = build_request_xml(
        function_xml, control_id, sender_password, user_password
    )
    root = post_xml(session, request_xml, logger)

    balances = []
    for balance in root.findall(".//accountbalance"):
        balances.append({
            "Account No": balance.findtext("glaccountno"),
            "Location": balance.findtext("locationid"),
            "Location Name": balance.findtext("locationname"),
            "Opening Balance (USD)": balance.findtext("startbalance") or "0",
            "Period Balance (USD)": balance.findtext("periodbalance") or "0",
            "Closing Balance (USD)": balance.findtext("endbalance") or "0",
        })

    dataframe = pd.DataFrame(balances)
    if dataframe.empty:
        logger.warning("Sage returned zero rows for %s-%02d.", year, month)
        return pd.DataFrame(columns=config.EXPECTED_COLUMNS)

    dataframe["Account Name"] = (
        dataframe["Account No"].map(account_map).fillna("Unknown")
    )
    dataframe["Account ID and name"] = (
        dataframe["Account No"].astype(str) + "--" + dataframe["Account Name"]
    )
    dataframe = dataframe[[
        "Account ID and name",
        "Location",
        "Location Name",
        "Opening Balance (USD)",
        "Period Balance (USD)",
        "Closing Balance (USD)",
    ]]
    dataframe.rename(columns={
        "Location Name": "Location name",
        "Opening Balance (USD)": "Opening balance (USD)",
        "Period Balance (USD)": "Period balance(USD)",
        "Closing Balance (USD)": "Closing balance (USD)",
    }, inplace=True)
    return dataframe[config.EXPECTED_COLUMNS]


def parse_month_token(token: str) -> int:
    cleaned = token.strip()
    if cleaned.isdigit():
        month = int(cleaned)
        if 1 <= month <= 12:
            return month
        raise ValueError(f"Month number out of range (1-12): {token}")

    abbr_lookup = {
        name.lower(): idx for idx, name in enumerate(calendar.month_abbr) if name
    }
    full_lookup = {
        name.lower(): idx for idx, name in enumerate(calendar.month_name) if name
    }
    lowered = cleaned.lower()
    if lowered in abbr_lookup:
        return abbr_lookup[lowered]
    if lowered in full_lookup:
        return full_lookup[lowered]
    raise ValueError(f"Unrecognized month value: {token}")


def month_file_name(year: int, month: int) -> str:
    return f"{calendar.month_abbr[month]}{str(year)[-2:]}.csv"


def open_months(today: Optional[date] = None) -> list[tuple[int, int]]:
    """Every month from config.LOCK_BEFORE up to last month, e.g. Jan26 ... Nov26 on 7 Dec 2026."""
    today = today or date.today()
    year, month = (int(x) for x in config.LOCK_BEFORE.split("-"))
    last = (today.year, today.month - 1) if today.month > 1 else (today.year - 1, 12)
    months = []
    while (year, month) <= last:
        months.append((year, month))
        year, month = (year, month + 1) if month < 12 else (year + 1, 1)
    return months


def resolve_target_months(
    year: Optional[int] = None,
    months: Optional[list[int]] = None,
) -> list[tuple[int, int]]:
    """--months given: those months of --year (default current year). Otherwise: the open months."""
    if months:
        target_year = year if year is not None else datetime.now().year
        return [(target_year, m) for m in sorted(set(months))]
    if year is not None and year != datetime.now().year:
        return [(year, m) for m in range(1, 13)]
    return open_months()


class ExtractionError(RuntimeError):
    pass


def extract(
    target_months: list[tuple[int, int]],
    logger: logging.Logger,
    now: Optional[datetime] = None,
) -> tuple[str, Path]:
    """Pull the months from Sage. Returns (pull_id, raw folder). Raises ExtractionError if any month fails;
    in that case nothing is left in raw/."""
    ensure_directories()
    if not target_months:
        raise ExtractionError("No months to pull.")
    pull_id = (now or datetime.now()).strftime(config.PULL_ID_FORMAT)
    final_folder = config.RAW_OUTPUT_DIR / pull_id
    if final_folder.exists():
        raise ExtractionError(f"A pull named {pull_id} already exists. Wait a minute and run again.")
    staging_folder = config.STAGING_DIR / pull_id
    shutil.rmtree(staging_folder, ignore_errors=True)
    staging_folder.mkdir(parents=True)

    logger.info(
        "Starting Sage GL extraction %s (months: %s).",
        pull_id, [month_file_name(y, m)[:-4] for y, m in target_months],
    )

    session = create_http_session()
    try:
        sender_password, user_password = get_sage_credentials(logger)
        account_map = get_account_map(
            session, sender_password, user_password, logger
        )

        successful_months = []
        failed_months = []

        for target_year, month in target_months:
            file_name = month_file_name(target_year, month)
            output_path = staging_folder / file_name

            logger.info(
                "Extracting %s %s.", calendar.month_name[month], target_year
            )
            try:
                dataframe = get_month_balances(
                    target_year, month, account_map, session,
                    sender_password, user_password, logger,
                )
                dataframe.to_csv(output_path, index=False)
                successful_months.append(file_name[:-4])
                logger.info(
                    "%s saved: %s rows.", file_name, len(dataframe),
                )
                time.sleep(config.REQUEST_SLEEP_SECONDS)
            except Exception:
                failed_months.append(file_name[:-4])
                logger.exception(
                    "Failed to extract %s %s.",
                    calendar.month_name[month], target_year,
                )

        logger.info(
            "Extraction summary: %s successful, %s failed.",
            len(successful_months), len(failed_months),
        )
        if failed_months:
            raise ExtractionError(
                f"Failed months: {', '.join(failed_months)}. Nothing was kept from this pull."
            )

        shutil.move(str(staging_folder), str(final_folder))
        logger.info("Raw pull directory: %s", final_folder)
        return pull_id, final_folder

    except Exception:
        shutil.rmtree(staging_folder, ignore_errors=True)
        raise
    finally:
        session.close()


def run_extraction(
    year: Optional[int] = None,
    months: Optional[list[int]] = None,
) -> int:
    """Pull only, without mapping or publishing (the full run is pipeline.py run)."""
    logger = setup_logging()
    try:
        extract(resolve_target_months(year, months), logger)
        logger.info("Requested months extracted successfully.")
        return 0
    except Exception:
        logger.critical("GL extraction could not be completed.", exc_info=True)
        return 1


def parse_arguments() -> argparse.Namespace:
    current_year = datetime.now().year
    parser = argparse.ArgumentParser(
        description="Extract monthly Sage Intacct GL balances (pull only; pipeline.py run does the full run)."
    )
    parser.add_argument(
        "--year",
        type=int,
        default=None,
        help=f"GL year for --month/--months (default: current year, {current_year}). "
             "With no months given, a past year pulls all 12 months; otherwise the open months are pulled.",
    )
    parser.add_argument(
        "--month",
        type=str,
        default=None,
        help="Single month to extract on demand (e.g. 10 or Oct).",
    )
    parser.add_argument(
        "--months",
        type=str,
        default=None,
        help="Comma-separated months to extract (e.g. 1,2,10 or Jan,Feb,Oct).",
    )
    return parser.parse_args()


if __name__ == "__main__":
    arguments = parse_arguments()
    selected_months: Optional[list[int]] = None
    if arguments.month:
        selected_months = [parse_month_token(arguments.month)]
    elif arguments.months:
        selected_months = [
            parse_month_token(m)
            for m in arguments.months.split(",")
            if m.strip()
        ]

    sys.exit(
        run_extraction(
            year=arguments.year,
            months=selected_months,
        )
    )
