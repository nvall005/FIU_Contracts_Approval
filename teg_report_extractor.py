#!/usr/bin/env python3
"""Extract TEG ServiceNow tickets and their form answers to TEG_Report.csv.

Two supported storage models:
  1) fields: TEG answers are columns on the ticket table itself.
  2) catalog_variables: TEG answers are Service Catalog variables associated
     with each Request Item through sc_item_option_mtom.

The get_hecvat(ticket_number) helper checks a ticket for a HECVAT Excel
attachment and downloads it as <ticket_number>_HECVAT.xlsx. The
hecvat_metadata(hecvat_file) helper extracts Critical Importance rows from the
"(backend scoring)" worksheet into HECVAT_Metadata.csv.

Configure the section below before running. Credentials are read from
environment variables; do not hard-code passwords in this file.
"""

from __future__ import annotations

import csv
import os
import re
import sys
import time
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Union

import requests
from openpyxl import load_workbook
from requests.auth import HTTPBasicAuth


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

INSTANCE_URL = os.getenv("SN_INSTANCE", "https://YOUR_INSTANCE.service-now.com").rstrip("/")
TICKET_TABLE = os.getenv("SN_TICKET_TABLE", "YOUR_TEG_TICKET_TABLE")
TICKET_NUMBER_FIELD = os.getenv("SN_NUMBER_FIELD", "number")
STATE_FIELD = os.getenv("SN_STATE_FIELD", "state")
TICKET_PREFIX = "TEG"
OUTPUT_CSV = os.getenv("TEG_OUTPUT_CSV", "TEG_Report.csv")

# Select "fields" when the answers are fields on TICKET_TABLE.
# Select "catalog_variables" when the answers are Service Catalog variables
# linked to a Request Item (sc_req_item) via sc_item_option_mtom.
DATA_MODE = os.getenv("TEG_DATA_MODE", "fields").strip().lower()

PAGE_SIZE = int(os.getenv("SN_PAGE_SIZE", "500"))
BATCH_SIZE = int(os.getenv("SN_BATCH_SIZE", "75"))
REQUEST_TIMEOUT = int(os.getenv("SN_REQUEST_TIMEOUT", "60"))
RETRY_COUNT = int(os.getenv("SN_RETRY_COUNT", "3"))
HECVAT_DOWNLOAD_DIR = Path(os.getenv("HECVAT_DOWNLOAD_DIR", ".")).expanduser()
# By default, only attachments whose filename contains "hecvat" are selected.
# Set SN_HECVAT_FILENAME_HINT="" to consider any .xlsx attachment on the ticket.
HECVAT_FILENAME_HINT = os.getenv("SN_HECVAT_FILENAME_HINT", "hecvat").strip().casefold()
VERIFY_SSL = os.getenv("SN_VERIFY_SSL", "true").strip().lower() not in {"0", "false", "no"}

# Option A: direct table fields.
# Replace each placeholder with the ServiceNow INTERNAL field name (element),
# not the field's display label. Example: "u_number_of_fiu_users".
QUESTION_FIELD_MAP: Dict[str, str] = {
    "1. This product/software/application will be used by how many people in FIU?": "REPLACE_WITH_INTERNAL_FIELD_1",
    "2. Will the software process or store any of the following sensitive data types?": "REPLACE_WITH_INTERNAL_FIELD_2",
    "3. Does the product/software require integration with any FIU platforms?": "REPLACE_WITH_INTERNAL_FIELD_3",
    "4. Where is the product/service hosted? (Off-Prem or On-Prem)": "REPLACE_WITH_INTERNAL_FIELD_4",
    "5. Will FIU write/develop custom application code in order to use this software?": "REPLACE_WITH_INTERNAL_FIELD_5",
    "6. If FIU SSO will not be used by this application, will student FIU emails be required for authentication?": "REPLACE_WITH_INTERNAL_FIELD_6",
    "7. Please select one of the following options that best describes the technology you are requesting:": "REPLACE_WITH_INTERNAL_FIELD_7",
    "8. Will any sensitive FIU information be stored by the vendor by using the product/software?": "REPLACE_WITH_INTERNAL_FIELD_8",
    "9. Is this technology being acquired for research or grant-funded purposes?": "REPLACE_WITH_INTERNAL_FIELD_9",
    "10. Does this application store/process credit cardholder information on FIU systems?": "REPLACE_WITH_INTERNAL_FIELD_10",
    "11. Is FIU required to use this product a regulatory, governmental, or institutional partnership (e.g., NCAA, BOG, Federal Govt, Baptist, PantherBook Pack)?": "REPLACE_WITH_INTERNAL_FIELD_11",
}

# Option B: Service Catalog variables.
# By default, each CSV question is matched to a variable whose question_text
# matches the question above. If your variable names/question labels differ,
# add aliases here. Each list can contain ServiceNow variable NAMEs and/or
# question labels. This is especially useful when a question is represented by
# several variables (e.g. separate sensitive-data checkboxes for Question 2).
VARIABLE_ALIASES: Dict[str, List[str]] = {
    # Example:
    # "2. Will the software process or store any of the following sensitive data types?":
    #     ["pii", "ephi", "pci_dss", "ferpa", "glba", "cui", "fiu_internal", "no_sensitive_data"],
}

QUESTION_COLUMNS = list(QUESTION_FIELD_MAP.keys())


# ---------------------------------------------------------------------------
# ServiceNow REST API client
# ---------------------------------------------------------------------------

class ServiceNowClient:
    def __init__(self) -> None:
        if "YOUR_INSTANCE" in INSTANCE_URL:
            raise ValueError("Set SN_INSTANCE to your ServiceNow instance URL.")
        if not TICKET_TABLE or "YOUR_" in TICKET_TABLE:
            raise ValueError("Set SN_TICKET_TABLE to the table containing the TEG tickets.")

        self.base_url = INSTANCE_URL
        self.session = requests.Session()
        self.session.headers.update({"Accept": "application/json"})

        bearer = os.getenv("SN_BEARER_TOKEN")
        username = os.getenv("SN_USERNAME")
        password = os.getenv("SN_PASSWORD")

        if bearer:
            self.session.headers["Authorization"] = f"Bearer {bearer}"
        elif username and password:
            self.session.auth = HTTPBasicAuth(username, password)
        else:
            raise ValueError(
                "Set either SN_BEARER_TOKEN or both SN_USERNAME and SN_PASSWORD."
            )

    def get(self, table: str, params: Dict[str, Any]) -> List[Dict[str, Any]]:
        url = f"{self.base_url}/api/now/table/{table}"
        last_error: Optional[Exception] = None

        for attempt in range(1, RETRY_COUNT + 1):
            try:
                response = self.session.get(
                    url,
                    params=params,
                    timeout=REQUEST_TIMEOUT,
                    verify=VERIFY_SSL,
                )
                if response.status_code in (429, 500, 502, 503, 504) and attempt < RETRY_COUNT:
                    time.sleep(attempt * 2)
                    continue
                response.raise_for_status()
                payload = response.json()
                if "result" not in payload:
                    raise RuntimeError(f"Unexpected ServiceNow response from {table}: {payload}")
                return payload["result"]
            except (requests.RequestException, ValueError, RuntimeError) as exc:
                last_error = exc
                if attempt < RETRY_COUNT:
                    time.sleep(attempt * 2)
                else:
                    break

        raise RuntimeError(f"ServiceNow request failed for table '{table}': {last_error}")

    def get_all(
        self,
        table: str,
        query: str,
        fields: Iterable[str],
        display_value: str = "true",
    ) -> List[Dict[str, Any]]:
        results: List[Dict[str, Any]] = []
        offset = 0
        field_list = ",".join(dict.fromkeys(fields))

        while True:
            params = {
                "sysparm_query": query,
                "sysparm_fields": field_list,
                "sysparm_limit": PAGE_SIZE,
                "sysparm_offset": offset,
                "sysparm_display_value": display_value,
                "sysparm_exclude_reference_link": "true",
                "sysparm_no_count": "true",
            }
            page = self.get(table, params)
            results.extend(page)
            if len(page) < PAGE_SIZE:
                break
            offset += PAGE_SIZE

        return results



def get_hecvat(
    ticket_number: str,
    client: Optional[ServiceNowClient] = None,
) -> bool:
    """Find and download a ticket's HECVAT .xlsx attachment.

    The file is saved as ``<ticket_number>_HECVAT.xlsx`` under
    ``HECVAT_DOWNLOAD_DIR``. Returns False only when the ticket or a matching
    HECVAT Excel attachment is not found. ServiceNow/API/download errors raise
    an exception rather than being mistaken for a missing attachment.

    By default, the attachment filename must contain "hecvat" and end in
    ".xlsx". Set SN_HECVAT_FILENAME_HINT to an empty string to match any .xlsx
    attachment on the ticket. Pass an existing ServiceNowClient to reuse its
    authenticated HTTP session.
    """
    ticket_number = (ticket_number or "").strip()
    if not ticket_number:
        raise ValueError("ticket_number cannot be empty.")
    if not re.fullmatch(r"[A-Za-z0-9_-]+", ticket_number):
        raise ValueError("ticket_number contains unsupported characters.")

    sn_client = client or ServiceNowClient()

    # Locate the ServiceNow record by its ticket number.
    ticket_records = sn_client.get(
        TICKET_TABLE,
        {
            "sysparm_query": f"{TICKET_NUMBER_FIELD}={ticket_number}",
            "sysparm_fields": f"sys_id,{TICKET_NUMBER_FIELD}",
            "sysparm_limit": "2",
            "sysparm_display_value": "false",
            "sysparm_exclude_reference_link": "true",
        },
    )

    if not ticket_records:
        print(f"No ServiceNow ticket found for {ticket_number}.")
        return False
    if len(ticket_records) > 1:
        raise RuntimeError(
            f"More than one record was returned for ticket number {ticket_number}; "
            "refusing to select an attachment from an ambiguous ticket."
        )

    ticket_sys_id = field_value(ticket_records[0].get("sys_id"))
    if not ticket_sys_id:
        raise RuntimeError(f"ServiceNow did not return a sys_id for {ticket_number}.")

    # Query the Attachment API for files associated with this ticket record.
    attachment_url = f"{sn_client.base_url}/api/now/attachment"
    metadata_response = sn_client.session.get(
        attachment_url,
        params={
            "sysparm_query": f"table_name={TICKET_TABLE}^table_sys_id={ticket_sys_id}",
            "sysparm_limit": "1000",
        },
        headers={"Accept": "application/json"},
        timeout=REQUEST_TIMEOUT,
        verify=VERIFY_SSL,
    )
    metadata_response.raise_for_status()

    try:
        metadata_payload = metadata_response.json()
    except ValueError as exc:
        raise RuntimeError(
            f"ServiceNow returned a non-JSON attachment listing for {ticket_number}."
        ) from exc

    if "result" not in metadata_payload:
        raise RuntimeError(
            f"Unexpected Attachment API response for {ticket_number}: {metadata_payload}"
        )

    attachments = metadata_payload.get("result") or []
    matching_attachments = []
    for attachment in attachments:
        original_name = str(attachment.get("file_name") or "")
        lower_name = original_name.casefold()
        is_xlsx = lower_name.endswith(".xlsx")
        name_matches = not HECVAT_FILENAME_HINT or HECVAT_FILENAME_HINT in lower_name
        if is_xlsx and name_matches and attachment.get("sys_id"):
            matching_attachments.append(attachment)

    if not matching_attachments:
        print(f"No matching HECVAT .xlsx attachment found for {ticket_number}.")
        return False

    # If multiple HECVAT spreadsheets are attached, choose the most recently
    # updated/created one. The Attachment API query is not assumed to be sorted.
    matching_attachments.sort(
        key=lambda item: str(
            item.get("sys_updated_on") or item.get("sys_created_on") or ""
        ),
        reverse=True,
    )
    if len(matching_attachments) > 1:
        print(
            f"Found {len(matching_attachments)} HECVAT spreadsheets for {ticket_number}; "
            "downloading the most recently updated one."
        )

    selected_attachment = matching_attachments[0]
    attachment_sys_id = str(selected_attachment["sys_id"])

    HECVAT_DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    output_path = HECVAT_DOWNLOAD_DIR / f"{ticket_number}_HECVAT.xlsx"
    temporary_path = output_path.with_name(output_path.name + ".part")
    download_url = (
        f"{sn_client.base_url}/api/now/attachment/{attachment_sys_id}/file"
    )

    try:
        downloaded = False
        last_error: Optional[Exception] = None
        for attempt in range(1, RETRY_COUNT + 1):
            try:
                with sn_client.session.get(
                    download_url,
                    headers={"Accept": "*/*"},
                    stream=True,
                    timeout=REQUEST_TIMEOUT,
                    verify=VERIFY_SSL,
                ) as download_response:
                    if (
                        download_response.status_code in (429, 500, 502, 503, 504)
                        and attempt < RETRY_COUNT
                    ):
                        time.sleep(attempt * 2)
                        continue
                    download_response.raise_for_status()
                    with temporary_path.open("wb") as output_file:
                        for chunk in download_response.iter_content(chunk_size=1024 * 64):
                            if chunk:
                                output_file.write(chunk)
                downloaded = True
                break
            except requests.RequestException as exc:
                last_error = exc
                if attempt < RETRY_COUNT:
                    time.sleep(attempt * 2)
                else:
                    break

        if not downloaded:
            raise RuntimeError(
                f"Unable to download HECVAT attachment for {ticket_number}: {last_error}"
            )

        if not temporary_path.is_file() or temporary_path.stat().st_size == 0:
            raise RuntimeError(
                f"The downloaded HECVAT attachment for {ticket_number} is empty."
            )
        if not zipfile.is_zipfile(temporary_path):
            raise RuntimeError(
                f"The attachment for {ticket_number} is not a valid .xlsx workbook. "
                "Check that the selected ServiceNow attachment is an Excel .xlsx file."
            )

        # Atomically replace an earlier download for this ticket, if present.
        temporary_path.replace(output_path)
    except Exception:
        temporary_path.unlink(missing_ok=True)
        raise

    print(f"Downloaded HECVAT for {ticket_number}: {output_path.resolve()}")
    return True


def hecvat_metadata(
    hecvat_file: Union[str, Path],
    output_csv: Optional[Union[str, Path]] = None,
) -> Path:
    """Extract Critical Importance HECVAT scoring metadata to a CSV file.

    Reads the ``(backend scoring)`` worksheet in ``hecvat_file``, keeps only
    rows where ``Default Importance`` equals ``Critical Importance``
    (case-insensitive, ignoring surrounding whitespace), and writes the
    ``Question``, ``Score Location``, and ``Potential Score`` columns plus a
    fourth ``HECVAT ID`` column containing sequential identifiers (HV1, HV2, ...).

    By default, ``HECVAT_Metadata.csv`` is created in the same directory as
    the source workbook. Pass ``output_csv`` to choose another output path.
    The CSV is created with its headers even when no rows meet the filter.

    Returns the path to the generated CSV file.
    """
    input_path = Path(hecvat_file).expanduser()
    if not input_path.is_file():
        raise FileNotFoundError(f"HECVAT Excel file not found: {input_path}")

    output_path = (
        Path(output_csv).expanduser()
        if output_csv is not None
        else input_path.parent / "HECVAT_Metadata.csv"
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)

    required_headers = (
        "Default Importance",
        "Question",
        "Score Location",
        "Potential Score",
    )
    normalized_headers = {
        header.casefold(): header for header in required_headers
    }

    workbook = load_workbook(input_path, read_only=True, data_only=True)
    try:
        worksheet_name = "(backend scoring)"
        if worksheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Worksheet '{worksheet_name}' was not found in {input_path.name}. "
                f"Available worksheets: {', '.join(workbook.sheetnames)}"
            )

        worksheet = workbook[worksheet_name]

        # Locate the header row rather than assuming it is always the first row.
        header_row_number: Optional[int] = None
        column_indexes: Dict[str, int] = {}
        for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            row_headers = {
                str(value).strip().casefold(): index
                for index, value in enumerate(row)
                if value is not None and str(value).strip()
            }
            if all(name in row_headers for name in normalized_headers):
                header_row_number = row_number
                column_indexes = {
                    canonical: row_headers[canonical.casefold()]
                    for canonical in required_headers
                }
                break

        if header_row_number is None:
            raise ValueError(
                f"Could not find all required columns in worksheet '{worksheet_name}'. "
                f"Expected: {', '.join(required_headers)}"
            )

        output_rows: List[Dict[str, Any]] = []
        for row in worksheet.iter_rows(
            min_row=header_row_number + 1, values_only=True
        ):
            importance_value = row[column_indexes["Default Importance"]] if column_indexes["Default Importance"] < len(row) else None
            if str(importance_value or "").strip().casefold() != "critical importance":
                continue

            # IDs are assigned only to rows that pass the Critical Importance
            # filter, so the sequence is continuous (HV1, HV2, HV3, ...).
            metadata_id = f"HV{len(output_rows) + 1}"
            output_rows.append({
                "Question": row[column_indexes["Question"]] if column_indexes["Question"] < len(row) else "",
                "Score Location": row[column_indexes["Score Location"]] if column_indexes["Score Location"] < len(row) else "",
                "Potential Score": row[column_indexes["Potential Score"]] if column_indexes["Potential Score"] < len(row) else "",
                "HECVAT ID": metadata_id,
            })
    finally:
        workbook.close()

    fieldnames = ["Question", "Score Location", "Potential Score", "HECVAT ID"]
    with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(output_rows)

    print(
        f"Created HECVAT metadata CSV: {output_path.resolve()} "
        f"({len(output_rows)} Critical Importance rows)"
    )
    return output_path


def field_value(value: Any) -> str:
    """Return a readable value from either a plain value or SN API field object."""
    if value is None:
        return ""
    if isinstance(value, dict):
        return str(value.get("display_value") or value.get("value") or "")
    return str(value)


def reference_id(value: Any) -> str:
    """Extract a sys_id from a Table API reference field."""
    if value is None:
        return ""
    if isinstance(value, dict):
        return str(value.get("value") or value.get("sys_id") or "")
    return str(value)


def batched(values: List[str], batch_size: int) -> Iterable[List[str]]:
    for start in range(0, len(values), batch_size):
        yield values[start:start + batch_size]


def normalize_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", (value or "").strip().lower())


# ---------------------------------------------------------------------------
# Ticket retrieval and extraction modes
# ---------------------------------------------------------------------------

def get_tickets(client: ServiceNowClient) -> List[Dict[str, Any]]:
    query = f"{TICKET_NUMBER_FIELD}STARTSWITH{TICKET_PREFIX}^ORDERBY{TICKET_NUMBER_FIELD}"
    fields = ["sys_id", TICKET_NUMBER_FIELD, STATE_FIELD]
    tickets = client.get_all(
        TICKET_TABLE,
        query,
        fields,
        display_value="all",
    )

    # Defensive prefix check in case the table/query returns unexpected records.
    return [
        ticket for ticket in tickets
        if field_value(ticket.get(TICKET_NUMBER_FIELD)).upper().startswith(TICKET_PREFIX)
    ]


def extract_from_fields(
    client: ServiceNowClient,
    tickets: List[Dict[str, Any]],
) -> List[Dict[str, str]]:
    field_names = list(QUESTION_FIELD_MAP.values())
    placeholders = [name for name in field_names if name.startswith("REPLACE_WITH_")]
    if placeholders:
        raise ValueError(
            "DATA_MODE='fields', but QUESTION_FIELD_MAP still contains placeholders. "
            "Replace them with the ServiceNow internal field names for the 11 answers."
        )

    # Re-fetch ticket records with answer fields included.
    ticket_ids = [field_value(ticket.get("sys_id")) for ticket in tickets]
    full_records: Dict[str, Dict[str, Any]] = {}
    for id_batch in batched(ticket_ids, BATCH_SIZE):
        query = f"sys_idIN{','.join(id_batch)}"
        fields = ["sys_id", TICKET_NUMBER_FIELD, STATE_FIELD, *field_names]
        records = client.get_all(TICKET_TABLE, query, fields, display_value="all")
        for record in records:
            full_records[field_value(record.get("sys_id"))] = record

    rows: List[Dict[str, str]] = []
    for ticket in tickets:
        sys_id = field_value(ticket.get("sys_id"))
        record = full_records.get(sys_id, ticket)
        row = {
            "Ticket Number": field_value(record.get(TICKET_NUMBER_FIELD)),
            "State": field_value(record.get(STATE_FIELD)),
        }
        for question, internal_name in QUESTION_FIELD_MAP.items():
            row[question] = field_value(record.get(internal_name))
        rows.append(row)

    return rows


def extract_from_catalog_variables(
    client: ServiceNowClient,
    tickets: List[Dict[str, Any]],
) -> List[Dict[str, str]]:
    """Extract RITM variables through sc_item_option_mtom -> sc_item_option -> item_option_new."""
    ticket_ids = [field_value(ticket.get("sys_id")) for ticket in tickets]
    ticket_ids = [item for item in ticket_ids if item]

    # Build request-item -> option sys_id relationships in batches.
    relationships: List[Dict[str, Any]] = []
    for id_batch in batched(ticket_ids, BATCH_SIZE):
        query = f"request_itemIN{','.join(id_batch)}"
        relationships.extend(
            client.get_all(
                "sc_item_option_mtom",
                query,
                ["request_item", "sc_item_option"],
                display_value="false",
            )
        )

    option_ids = sorted({
        reference_id(rel.get("sc_item_option"))
        for rel in relationships
        if reference_id(rel.get("sc_item_option"))
    })

    # Fetch option answer records in batches.
    option_records: Dict[str, Dict[str, Any]] = {}
    for id_batch in batched(option_ids, BATCH_SIZE):
        query = f"sys_idIN{','.join(id_batch)}"
        records = client.get_all(
            "sc_item_option",
            query,
            ["sys_id", "value", "item_option_new"],
            display_value="false",
        )
        for record in records:
            option_records[field_value(record.get("sys_id"))] = record

    variable_ids = sorted({
        reference_id(record.get("item_option_new"))
        for record in option_records.values()
        if reference_id(record.get("item_option_new"))
    })

    # Fetch variable definitions (name + user-facing question text) in batches.
    variable_definitions: Dict[str, Dict[str, Any]] = {}
    for id_batch in batched(variable_ids, BATCH_SIZE):
        query = f"sys_idIN{','.join(id_batch)}"
        records = client.get_all(
            "item_option_new",
            query,
            ["sys_id", "name", "question_text"],
            display_value="true",
        )
        for record in records:
            variable_definitions[field_value(record.get("sys_id"))] = record

    # Variables are indexed by both their internal name and displayed question.
    values_by_ticket: Dict[str, Dict[str, str]] = {}
    for rel in relationships:
        ticket_id = reference_id(rel.get("request_item"))
        option_id = reference_id(rel.get("sc_item_option"))
        option = option_records.get(option_id)
        if not ticket_id or not option:
            continue

        variable_id = reference_id(option.get("item_option_new"))
        definition = variable_definitions.get(variable_id, {})
        variable_name = field_value(definition.get("name"))
        question_text = field_value(definition.get("question_text"))
        answer = field_value(option.get("value"))

        ticket_values = values_by_ticket.setdefault(ticket_id, {})
        if variable_name:
            ticket_values[normalize_key(variable_name)] = answer
        if question_text:
            ticket_values[normalize_key(question_text)] = answer

    rows: List[Dict[str, str]] = []
    for ticket in tickets:
        ticket_id = field_value(ticket.get("sys_id"))
        ticket_values = values_by_ticket.get(ticket_id, {})
        row = {
            "Ticket Number": field_value(ticket.get(TICKET_NUMBER_FIELD)),
            "State": field_value(ticket.get(STATE_FIELD)),
        }

        for question in QUESTION_COLUMNS:
            aliases = VARIABLE_ALIASES.get(question, [question])
            matches: List[tuple[str, str]] = []
            seen = set()
            for alias in aliases:
                normalized = normalize_key(alias)
                if normalized in ticket_values and normalized not in seen:
                    matches.append((alias, ticket_values[normalized]))
                    seen.add(normalized)

            # When several named variables map to one question (e.g. separate
            # sensitive-data checkboxes), retain the name/value pair for clarity.
            if len(matches) == 1:
                row[question] = matches[0][1]
            elif len(matches) > 1:
                row[question] = "; ".join(
                    f"{name}: {value}" for name, value in matches if value != ""
                )
            else:
                row[question] = ""

        rows.append(row)

    return rows


def write_csv(rows: List[Dict[str, str]]) -> None:
    fieldnames = ["Ticket Number", "State", *QUESTION_COLUMNS]
    output_path = os.path.abspath(OUTPUT_CSV)
    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    with open(output_path, "w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

    print(f"Created: {output_path}")
    print(f"Tickets exported: {len(rows)}")
    print(f"Columns: {len(fieldnames)} (Ticket Number, State, and 11 TEG questions)")


def main() -> int:
    if DATA_MODE not in {"fields", "catalog_variables"}:
        print("TEG_DATA_MODE must be either 'fields' or 'catalog_variables'.", file=sys.stderr)
        return 2

    try:
        client = ServiceNowClient()
        print(f"Retrieving tickets from table '{TICKET_TABLE}' with number prefix '{TICKET_PREFIX}'...")
        tickets = get_tickets(client)
        print(f"Tickets retrieved: {len(tickets)}")

        if DATA_MODE == "fields":
            rows = extract_from_fields(client, tickets)
        else:
            rows = extract_from_catalog_variables(client, tickets)

        write_csv(rows)
        return 0

    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
