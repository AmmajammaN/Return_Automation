import atexit
import pdfplumber
import pandas as pd
import os
import shutil
import subprocess
import sys
import time
from copy import copy
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import datetime,timedelta
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule

THIRD_PARTY_LOW_CREDIT_COMMENT = (
    "Denied: Estimated credit amount is less than $15.00 "
    "and is not eligible for return as per policy"
)
THIRD_PARTY_MINIMUM_CREDIT = Decimal("15.00")
NDC_PRODUCT_PATTERN = (
    r"^(?:(?:GA|VA)\s*-\s*)?"
    r"(?:\d{10,11}|\d{5}-\d{3}-\d{2}|"
    r"(?=[A-Z0-9]{10,13}$)(?=[A-Z0-9]*[A-Z])"
    r"(?=[A-Z0-9]*\d)[A-Z0-9]+)$"
)

def report_globalprotect_status():
    if os.name != "nt":
        print("[VPN] GlobalProtect status check is supported only on Windows.")
        return None

    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        print("[VPN] Unable to check GlobalProtect status: PowerShell was not found.")
        return None

    command = (
        "Get-NetAdapter -ErrorAction Stop | "
        "Where-Object { $_.Status -eq 'Up' -and "
        "($_.Name -match 'PANGP|GlobalProtect|Palo Alto' -or "
        "$_.InterfaceDescription -match 'PANGP|GlobalProtect|Palo Alto') } | "
        "Select-Object -ExpandProperty Name"
    )
    try:
        result = subprocess.run(
            [powershell, "-NoProfile", "-NonInteractive", "-Command", command],
            capture_output=True,
            text=True,
            timeout=10,
            check=False
        )
    except subprocess.TimeoutExpired:
        print("[VPN] Unable to check GlobalProtect status: PowerShell timed out.")
        return None
    except OSError as error:
        print(f"[VPN] Unable to check GlobalProtect status: {error}")
        return None

    if result.returncode != 0:
        error_message = result.stderr.strip() or "PowerShell returned an error."
        print(f"[VPN] Unable to check GlobalProtect status: {error_message}")
        return None

    if result.stdout.strip():
        print("[VPN] GlobalProtect adapter is up (VPN likely connected).")
        return True
    else:
        print("[VPN] No active GlobalProtect adapter found (VPN not connected).")
        return False

def find_current_month_returns_tracker(root_path, use_daily_backup=False):
    current_month = datetime.now().replace(day=1)
    previous_month = current_month - timedelta(days=1)
    try:
        return _find_month_returns_tracker(
            root_path,
            current_month,
            use_daily_backup
        )
    except FileNotFoundError as current_month_error:
        print(
            f"[Tracker] No tracker found for "
            f"{current_month.strftime('%B %Y')}; trying the previous "
            f"month ({previous_month.strftime('%B %Y')})."
        )
        try:
            return _find_month_returns_tracker(
                root_path,
                previous_month,
                use_daily_backup
            )
        except FileNotFoundError as previous_month_error:
            raise FileNotFoundError(
                "No tracker was found for either "
                f"{current_month.strftime('%B %Y')} or "
                f"{previous_month.strftime('%B %Y')}. Current-month "
                f"lookup error: {current_month_error}; previous-month "
                f"lookup error: {previous_month_error}"
            ) from previous_month_error

def _find_month_returns_tracker(
    root_path,
    now,
    use_daily_backup=False
):
    year_marker = str(now.year)
    month_abbreviation = now.strftime("%b").upper()
    quarter_pattern = re.compile(r"(?:Q|A)[1-4]")

    def raise_walk_error(error):
        raise error

    quarter_paths = []
    for current_root, directory_names, _ in os.walk(
        root_path,
        onerror=raise_walk_error
    ):
        for directory_name in list(directory_names):
            normalized_name = re.sub(
                r"[^A-Z0-9]", "", directory_name.upper()
            )
            if (
                year_marker in normalized_name
                and month_abbreviation in normalized_name
                and quarter_pattern.search(normalized_name)
            ):
                quarter_paths.append(
                    os.path.join(current_root, directory_name)
                )
                directory_names.remove(directory_name)

    if not quarter_paths:
        raise FileNotFoundError(
            "No quarter folder found for "
            f"{now.strftime('%b')} {now.year} under {root_path}"
        )
    if len(quarter_paths) > 1:
        raise RuntimeError(
            "Multiple quarter folders include the target month: "
            + ", ".join(quarter_paths)
        )

    full_month_name = now.strftime("%B").upper()
    month_paths = []
    with os.scandir(quarter_paths[0]) as entries:
        for entry in entries:
            if not entry.is_dir():
                continue
            normalized_name = re.sub(
                r"[^A-Z0-9]", "", entry.name.upper()
            )
            if (
                year_marker in normalized_name
                and (
                    full_month_name in normalized_name
                    or month_abbreviation in normalized_name
                )
            ):
                month_paths.append(entry.path)

    if not month_paths:
        raise FileNotFoundError(
            "No month/year folder found for "
            f"{month_abbreviation.title()} {now.year} "
            f"inside {quarter_paths[0]}"
        )
    if len(month_paths) > 1:
        raise RuntimeError(
            "Multiple month/year folders found: " + ", ".join(month_paths)
        )

    tracker_directory = month_paths[0]
    if use_daily_backup:
        backup_paths = []
        with os.scandir(month_paths[0]) as entries:
            for entry in entries:
                if not entry.is_dir():
                    continue
                normalized_name = re.sub(
                    r"[^A-Z0-9]", "", entry.name.upper()
                )
                if "DAILYBACKUP" in normalized_name:
                    backup_paths.append(entry.path)

        month_backup_paths = [
            path for path in backup_paths
            if month_abbreviation in re.sub(
                r"[^A-Z0-9]",
                "",
                os.path.basename(path).upper()
            )
        ]
        if month_backup_paths:
            backup_paths = month_backup_paths
        if not backup_paths:
            raise FileNotFoundError(
                f"No Daily Backup folder found inside {month_paths[0]}"
            )
        if len(backup_paths) > 1:
            raise RuntimeError(
                "Multiple Daily Backup folders found: "
                + ", ".join(backup_paths)
            )
        tracker_directory = backup_paths[0]

    tracker_paths = []
    with os.scandir(tracker_directory) as entries:
        for entry in entries:
            if not entry.is_file() or entry.name.startswith("~$"):
                continue
            if os.path.splitext(entry.name)[1].casefold() not in {
                ".xlsx",
                ".xlsm",
                ".xlsb",
                ".xls"
            }:
                continue
            normalized_name = re.sub(
                r"[^A-Z0-9]", "", entry.name.upper()
            )
            if (
                year_marker in normalized_name
                and month_abbreviation in normalized_name
                and "EXPIRED" in normalized_name
                and "RETURN" in normalized_name
                and "TRACKER" in normalized_name
            ):
                tracker_paths.append(entry.path)

    expected_stems = {
        re.sub(
            r"[^A-Z0-9]",
            "",
            f"{month_name}{year_marker}EXPIREDRETURNCHECKINGTRACKER"
        )
        for month_name in (month_abbreviation, full_month_name)
    }
    exact_trackers = [
        path for path in tracker_paths
        if re.sub(
            r"[^A-Z0-9]",
            "",
            os.path.splitext(os.path.basename(path))[0].upper()
        ) in expected_stems
    ]
    if exact_trackers:
        tracker_paths = exact_trackers

    if not tracker_paths:
        raise FileNotFoundError(
            "No Excel tracker found for "
            f"{month_abbreviation.title()} {now.year} "
            f"inside {tracker_directory}"
        )
    if len(tracker_paths) > 1:
        if use_daily_backup:
            tracker_paths.sort(
                key=lambda path: (os.path.getmtime(path), path.casefold())
            )
            return tracker_paths[-1]
        raise RuntimeError(
            "Multiple Excel trackers found for the target month: "
            + ", ".join(tracker_paths)
        )
    return tracker_paths[0]

def normalize_debit_memo_name(value):
    normalized = re.sub(r"[^A-Z0-9]", "", str(value).upper())
    if normalized.startswith("DM") and len(normalized) > 2:
        normalized = normalized[2:]
    return normalized

def debit_memo_names_match(left_value, right_value):
    left_name = normalize_debit_memo_name(left_value)
    right_name = normalize_debit_memo_name(right_value)
    if not left_name or not right_name:
        return False
    return (
        left_name == right_name
        or (
            len(right_name) >= 3
            and right_name in left_name
        )
        or (
            len(left_name) >= 3
            and left_name in right_name
        )
        or left_name.startswith(right_name)
        or right_name.startswith(left_name)
    )

def stage_debit_memo_pdfs(source_folder, destination_folder, debit_memo_records):
    requested_names = {}
    for _, _, debit_memo_name in debit_memo_records:
        normalized_name = normalize_debit_memo_name(debit_memo_name)
        requested_names.setdefault(normalized_name, debit_memo_name)
    if not requested_names:
        raise ValueError(
            "No debit memo names were fetched from the tracker."
        )

    source_paths = {}
    with os.scandir(source_folder) as entries:
        for entry in entries:
            if (
                not entry.is_file()
                or entry.name.startswith("~$")
                or os.path.splitext(entry.name)[1].casefold() != ".pdf"
            ):
                continue
            normalized_stem = normalize_debit_memo_name(
                os.path.splitext(entry.name)[0]
            )
            for normalized_name in requested_names:
                if debit_memo_names_match(normalized_stem, normalized_name):
                    source_paths.setdefault(normalized_name, []).append(entry.path)
                    break

    missing_names = [
        debit_memo_name
        for normalized_name, debit_memo_name in requested_names.items()
        if normalized_name not in source_paths
    ]
    if missing_names and len(missing_names) == len(requested_names):
        raise FileNotFoundError(
            "No matching PDF found in "
            f"{source_folder} for debit memo(s): "
            + ", ".join(missing_names)
        )
    if missing_names:
        print(
            "[PDF] No matching server PDF found for "
            + ", ".join(missing_names)
            + "; skipping those debit memos."
        )

    duplicate_matches = {
        requested_names[normalized_name]: paths
        for normalized_name, paths in source_paths.items()
        if len(paths) > 1
    }
    if duplicate_matches:
        duplicate_details = "; ".join(
            f"{debit_memo_name}: {', '.join(paths)}"
            for debit_memo_name, paths in duplicate_matches.items()
        )
        raise RuntimeError(
            "Multiple server PDFs matched debit memo names: "
            + duplicate_details
        )

    os.makedirs(destination_folder, exist_ok=True)
    existing_pdf_files = [
        file for file in os.listdir(destination_folder)
        if not file.startswith("~$") and file.lower().endswith(".pdf")
    ]
    for file in existing_pdf_files:
        pdf_path = os.path.join(destination_folder, file)
        try:
            os.remove(pdf_path)
        except OSError as error:
            raise OSError(
                f"Could not delete existing PDF {pdf_path}: {error}"
            ) from error

    copied_paths = []
    for normalized_name in requested_names:
        if normalized_name not in source_paths:
            continue
        source_path = source_paths[normalized_name][0]
        destination_path = os.path.join(
            destination_folder,
            os.path.basename(source_path)
        )
        try:
            shutil.copy2(source_path, destination_path)
        except OSError as error:
            raise OSError(
                f"Could not copy server PDF {source_path} to "
                f"{destination_path}: {error}"
            ) from error
        copied_paths.append(destination_path)
        print(f"[PDF] Copied {source_path} to {destination_path}")

    print(
        f"[PDF] Deleted {len(existing_pdf_files)} existing PDF file(s) and "
        f"copied {len(copied_paths)} server PDF file(s) into "
        f"{destination_folder}."
    )
    return copied_paths

def find_open_unprocessed_debit_memo(
    tracker_path,
    debit_memo_name,
    requested_count,
    type_of_return=None
):
    normalized_name = (
        normalize_debit_memo_name(debit_memo_name)
        if debit_memo_name
        else ""
    )
    normalized_type_of_return = (
        re.sub(r"[^A-Z0-9]", "", str(type_of_return).upper())
        if type_of_return
        else ""
    )
    if normalized_name and len(normalized_name) < 3:
        raise ValueError(
            "Enter at least 3 letters or numbers from the debit memo name."
        )
    workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    matches = []
    matching_statuses = set()
    processor_header_found = False
    status_header_found = False
    debit_memo_header_found = False
    processed_by_header_found = False
    type_of_return_header_found = False
    matching_header_row_found = False
    try:
        for worksheet in workbook.worksheets:
            header_row = None
            processor_column = None
            status_column = None
            debit_memo_column = None
            processed_by_column = None
            type_of_return_column = None
            header_scan_limit = min(worksheet.max_row or 1, 20)
            for row_number, row in enumerate(
                worksheet.iter_rows(
                    min_row=1,
                    max_row=header_scan_limit,
                    values_only=True
                ),
                start=1
            ):
                row_processor_column = None
                row_status_column = None
                row_debit_memo_column = None
                row_processed_by_column = None
                row_type_of_return_column = None
                for column_number, value in enumerate(row, start=1):
                    normalized_header = re.sub(
                        r"[^A-Z0-9]",
                        "",
                        str(value).upper()
                    ) if value is not None else ""
                    if normalized_header == "PROCESSOR":
                        row_processor_column = column_number
                    elif normalized_header == "STATUS":
                        row_status_column = column_number
                    elif normalized_header == "DEBITMEMO":
                        row_debit_memo_column = column_number
                    elif normalized_header == "PROCESSEDBY":
                        row_processed_by_column = column_number
                    elif normalized_header == "TYPEOFRETURN":
                        row_type_of_return_column = column_number
                if row_processor_column is not None:
                    processor_header_found = True
                if row_status_column is not None:
                    status_header_found = True
                if row_debit_memo_column is not None:
                    debit_memo_header_found = True
                if row_processed_by_column is not None:
                    processed_by_header_found = True
                if row_type_of_return_column is not None:
                    type_of_return_header_found = True
                if (
                    row_processor_column is not None
                    and row_status_column is not None
                    and row_debit_memo_column is not None
                    and row_processed_by_column is not None
                    and (
                        not normalized_type_of_return
                        or row_type_of_return_column is not None
                    )
                ):
                    header_row = row_number
                    processor_column = row_processor_column
                    status_column = row_status_column
                    debit_memo_column = row_debit_memo_column
                    processed_by_column = row_processed_by_column
                    type_of_return_column = row_type_of_return_column
                    matching_header_row_found = True
                    break

            if header_row is None:
                continue

            row_columns = [
                processor_column,
                status_column,
                debit_memo_column,
                processed_by_column
            ]
            if type_of_return_column is not None:
                row_columns.append(type_of_return_column)
            processor_values = worksheet.iter_rows(
                min_row=header_row + 1,
                min_col=min(row_columns),
                max_col=max(row_columns),
                values_only=True
            )
            first_column = min(row_columns)
            for row_number, row in enumerate(
                processor_values,
                start=header_row + 1
            ):
                status_value = row[status_column - first_column]
                debit_memo_value = row[debit_memo_column - first_column]
                if (
                    debit_memo_value is None
                    or not str(debit_memo_value).strip()
                ):
                    continue
                normalized_value = normalize_debit_memo_name(
                    debit_memo_value
                )
                if (
                    normalized_name
                    and normalized_name not in normalized_value
                ):
                    continue
                normalized_status = re.sub(
                    r"[^A-Z0-9]",
                    "",
                    str(status_value or "").upper()
                )
                if normalized_type_of_return:
                    type_value = row[
                        type_of_return_column - first_column
                    ]
                    normalized_row_type = re.sub(
                        r"[^A-Z0-9]",
                        "",
                        str(type_value or "").upper()
                    )
                    if normalized_row_type != normalized_type_of_return:
                        continue
                matching_statuses.add(
                    str(status_value).strip()
                    if status_value is not None
                    and str(status_value).strip()
                    else "<blank>"
                )
                if normalized_status == "OPEN":
                    record = (
                        worksheet.title,
                        row_number,
                        str(debit_memo_value).strip()
                    )
                    matches.append(record)
    finally:
        workbook.close()

    if not processor_header_found:
        raise ValueError(
            f"No 'Processor' column found in tracker: {tracker_path}"
        )
    if not status_header_found:
        raise ValueError(
            f"No 'Status' column found in tracker: {tracker_path}"
        )
    if not debit_memo_header_found:
        raise ValueError(
            f"No 'Debit Memo' column found in tracker: {tracker_path}"
        )
    if not processed_by_header_found:
        raise ValueError(
            f"No 'Processed By' column found in tracker: {tracker_path}"
        )
    if normalized_type_of_return and not type_of_return_header_found:
        raise ValueError(
            f"No 'Type of Return' column found in tracker: {tracker_path}"
        )
    if not matching_header_row_found:
        required_header_names = (
            "'Processor', 'Status', 'Debit Memo', 'Processed By', and "
            "'Type of Return'"
            if normalized_type_of_return
            else "'Processor', 'Status', 'Debit Memo', and 'Processed By'"
        )
        raise ValueError(
            f"The {required_header_names} columns were not found on the "
            f"same header row in tracker: {tracker_path}"
        )
    if normalized_name and not matches and matching_statuses:
        print(
            f"[Tracker] Debit memo text '{debit_memo_name}' was found, "
            "but no matching row has Status 'Open'. Status values found: "
            + ", ".join(sorted(matching_statuses))
        )
    return matches[:requested_count]

def update_processed_by_for_debit_memos(
    tracker_path,
    debit_memo_name,
    processor_debit_memos,
    processed_by_name,
    type_of_return=None
):
    if type_of_return is not None and type_of_return not in {
        "DC",
        "DIRECT",
        "THIRD-PARTY"
    }:
        raise ValueError(
            f"Unsupported Type of Return: {type_of_return!r}"
        )
    keep_vba = os.path.splitext(tracker_path)[1].casefold() == ".xlsm"
    workbook = load_workbook(tracker_path, keep_vba=keep_vba)
    required_headers = {
        "PROCESSOR",
        "STATUS",
        "DEBITMEMO",
        "PROCESSEDBY"
    }
    if type_of_return is not None:
        required_headers.add("TYPEOFRETURN")
    searchable_headers = set(required_headers)
    updated_cells = []
    updated_rows = set()
    try:
        for sheet_name, row_number, debit_memo_name in processor_debit_memos:
            worksheet = workbook[sheet_name]
            columns = {}
            for candidate_row, values in enumerate(
                worksheet.iter_rows(
                    min_row=1,
                    max_row=min(worksheet.max_row or 1, 20),
                    values_only=True
                ),
                start=1
            ):
                candidate_columns = {}
                for column_number, value in enumerate(values, start=1):
                    if value is None:
                        continue
                    normalized_header = re.sub(
                        r"[^A-Z0-9]", "", str(value).upper()
                    )
                    if normalized_header in searchable_headers:
                        candidate_columns[normalized_header] = column_number
                for header, column_number in candidate_columns.items():
                    columns.setdefault(header, column_number)

            missing_headers = required_headers.difference(columns)
            if missing_headers:
                raise ValueError(
                    f"Could not locate tracker columns in worksheet "
                    f"'{sheet_name}': {', '.join(sorted(missing_headers))}."
                )
            processor_value = worksheet.cell(
                row=row_number,
                column=columns["PROCESSOR"]
            ).value
            status_value = worksheet.cell(
                row=row_number,
                column=columns["STATUS"]
            ).value
            memo_value = worksheet.cell(
                row=row_number,
                column=columns["DEBITMEMO"]
            ).value
            processed_by_value = worksheet.cell(
                row=row_number,
                column=columns["PROCESSEDBY"]
            ).value

            normalized_status = re.sub(
                r"[^A-Z0-9]", "", str(status_value or "").upper()
            )
            normalized_memo = re.sub(
                r"[^A-Z0-9]", "", str(memo_value or "").upper()
            )
            if (
                normalized_status not in {"OPEN", "APPROVALRECEIVED"}
                or not debit_memo_names_match(normalized_memo, debit_memo_name)
                or (
                    processed_by_value is not None
                    and str(processed_by_value).strip()
                    and str(processed_by_value).strip() != "1"
                    and processed_by_value != 1
                    and processed_by_name
                    and str(processed_by_value).strip().casefold()
                    != str(processed_by_name).strip().casefold()
                )
            ):
                raise RuntimeError(
                    f"Tracker row {row_number} in '{sheet_name}' changed "
                    "after it was listed; no updates were saved."
                )

            if processed_by_name:
                processed_by_cell = worksheet.cell(
                    row=row_number,
                    column=columns["PROCESSEDBY"]
                )
                processed_by_cell.value = processed_by_name
                processed_by_font = copy(processed_by_cell.font)
                processed_by_font.sz = 9
                processed_by_cell.font = processed_by_font
                processed_by_alignment = copy(processed_by_cell.alignment)
                processed_by_alignment.horizontal = "center"
                processed_by_alignment.vertical = "center"
                processed_by_cell.alignment = processed_by_alignment
                updated_cells.append(
                    (
                        sheet_name,
                        row_number,
                        columns["PROCESSEDBY"],
                        processed_by_name
                    )
                )
                updated_rows.add((sheet_name, row_number))

            if type_of_return is not None:
                worksheet.cell(
                    row=row_number,
                    column=columns["TYPEOFRETURN"]
                ).value = type_of_return
                updated_cells.append(
                    (
                        sheet_name,
                        row_number,
                        columns["TYPEOFRETURN"],
                        type_of_return
                    )
                )
                updated_rows.add((sheet_name, row_number))

        workbook.save(tracker_path)
    finally:
        workbook.close()

    verification_workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        for sheet_name, row_number, column_number, expected_value in updated_cells:
            saved_value = verification_workbook[sheet_name].cell(
                row=row_number,
                column=column_number
            ).value
            if saved_value != expected_value:
                raise RuntimeError(
                    f"Could not verify the tracker update in {sheet_name} "
                    f"row {row_number}, column {column_number} of "
                    f"{tracker_path}."
                )
    finally:
        verification_workbook.close()

    return len(updated_rows)

def is_direct_return_type(value):
    normalized_type = re.sub(
        r"[^A-Z0-9]",
        "",
        str(value or "").upper()
    )
    return normalized_type == "DC" or (
        "DIRECT" in normalized_type
        and "INDIRECT" not in normalized_type
    )

def update_sent_for_approval_date(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name
):
    keep_vba = os.path.splitext(tracker_path)[1].casefold() == ".xlsm"
    workbook = load_workbook(tracker_path, keep_vba=keep_vba)
    current_date = datetime.now().date()
    is_direct_return = False
    try:
        worksheet = workbook[sheet_name]
        date_column = None
        memo_column = None
        status_column = None
        type_of_return_column = None
        for candidate_row, values in enumerate(
            worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 20),
                values_only=True
            ),
            start=1
        ):
            for column_number, value in enumerate(values, start=1):
                if value is None:
                    continue
                normalized_header = re.sub(
                    r"[^A-Z0-9]", "", str(value).upper()
                )
                if normalized_header == "SENTFORAPPROVALDATE":
                    date_column = column_number
                elif normalized_header == "DEBITMEMO":
                    memo_column = column_number
                elif normalized_header == "STATUS":
                    status_column = column_number
                elif normalized_header == "TYPEOFRETURN":
                    type_of_return_column = column_number

        if date_column is None:
            raise ValueError(
                "No 'Sent for Approval Date' column found in tracker: "
                f"{tracker_path}"
            )
        if memo_column is None:
            raise ValueError(
                "No 'Debit Memo' column found in tracker: "
                f"{tracker_path}"
            )
        if status_column is None:
            raise ValueError(
                "No 'Status' column found in tracker: "
                f"{tracker_path}"
            )
        if type_of_return_column is None:
            raise ValueError(
                "No 'Type of Return' column found in tracker: "
                f"{tracker_path}"
            )

        memo_value = worksheet.cell(
            row=row_number,
            column=memo_column
        ).value
        if not debit_memo_names_match(memo_value, debit_memo_name):
            raise RuntimeError(
                f"Tracker row {row_number} in '{sheet_name}' changed "
                "after conversion; Sent for Approval Date was not saved."
            )

        type_of_return_value = worksheet.cell(
            row=row_number,
            column=type_of_return_column
        ).value
        is_direct_return = is_direct_return_type(type_of_return_value)
        date_cell = worksheet.cell(row=row_number, column=date_column)
        date_cell.value = current_date
        date_cell.number_format = "mm/dd/yyyy"
        status_cell = worksheet.cell(row=row_number, column=status_column)
        status_cell.value = (
            "Send for Approval"
            if is_direct_return
            else "Approval Received"
        )

        for cell in (date_cell, status_cell):
            cell_font = copy(cell.font)
            cell_font.sz = 9
            cell.font = cell_font
            cell_alignment = copy(cell.alignment)
            cell_alignment.horizontal = "center"
            cell_alignment.vertical = "center"
            cell.alignment = cell_alignment
        workbook.save(tracker_path)
    finally:
        workbook.close()

    verification_workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        saved_value = verification_workbook[sheet_name].cell(
            row=row_number,
            column=date_column
        ).value
        saved_status = verification_workbook[sheet_name].cell(
            row=row_number,
            column=status_column
        ).value
        expected_status = (
            "Send for Approval"
            if is_direct_return
            else "Approval Received"
        )
        if saved_value is None or saved_status != expected_status:
            raise RuntimeError(
                f"Could not verify Sent for Approval Date or Status in "
                f"{sheet_name} row {row_number} of {tracker_path}; "
                f"expected status '{expected_status}'."
            )
    finally:
        verification_workbook.close()

    return current_date

def get_last_total_approved_amount(conversion_excel_path):
    workbook = load_workbook(
        conversion_excel_path,
        read_only=True,
        data_only=True
    )
    try:
        metadata_amount = None
        if "_TrackerMetadata" in workbook.sheetnames:
            metadata_amount = workbook["_TrackerMetadata"]["A1"].value
            if not isinstance(metadata_amount, (int, float)):
                raise ValueError(
                    "The saved approved amount metadata is invalid in "
                    f"{conversion_excel_path}"
                )
        worksheet = workbook.active
        headers = {
            re.sub(r"[^A-Z0-9]", "", str(cell.value).upper()):
            cell.column
            for cell in worksheet[2]
            if cell.value is not None
        }
        description_column = headers.get("DESCRIPTION")
        approved_amount_column = headers.get(
            "AMOUNTAPPROVEDBYLIFESTAR"
        )
        if description_column is None or approved_amount_column is None:
            raise ValueError(
                "Could not find 'DESCRIPTION' or "
                "'Amount approved by Lifestar' in conversion workbook: "
                f"{conversion_excel_path}"
            )
        if metadata_amount is not None:
            return metadata_amount

        product_id_column = headers.get("NDCUPC")
        detail_total = Decimal("0")
        has_numeric_detail_amount = False
        if product_id_column is not None:
            for row_number in range(3, worksheet.max_row + 1):
                product_id = str(
                    worksheet.cell(
                        row=row_number,
                        column=product_id_column
                    ).value or ""
                ).strip()
                product_id_digits = re.sub(r"\D", "", product_id)
                if len(product_id_digits) not in {10, 11, 12, 13}:
                    continue
                amount_value = worksheet.cell(
                    row=row_number,
                    column=approved_amount_column
                ).value
                if amount_value is None or str(amount_value).strip() == "":
                    continue
                try:
                    detail_amount = Decimal(
                        str(amount_value)
                        .replace("$", "")
                        .replace(",", "")
                        .strip()
                    )
                except InvalidOperation:
                    continue
                if detail_amount.is_finite():
                    detail_total += detail_amount
                    has_numeric_detail_amount = True

        matched_amount = None
        for row_number in range(worksheet.max_row, 2, -1):
            description = str(
                worksheet.cell(
                    row=row_number,
                    column=description_column
                ).value or ""
            ).strip().casefold()
            if description in {"total", "total approved amount"}:
                matched_amount = worksheet.cell(
                    row=row_number,
                    column=approved_amount_column
                ).value
                if (
                    isinstance(matched_amount, str)
                    and matched_amount.startswith("=")
                ):
                    matched_amount = None
                break
        if matched_amount is None or matched_amount == 0:
            formula_workbook = load_workbook(
                conversion_excel_path,
                read_only=True,
                data_only=False
            )
            try:
                formula_sheet = formula_workbook.active
                formula_headers = {
                    re.sub(r"[^A-Z0-9]", "", str(cell.value).upper()):
                    cell.column
                    for cell in formula_sheet[2]
                    if cell.value is not None
                }
                formula_description_column = formula_headers.get(
                    "DESCRIPTION"
                )
                formula_amount_column = formula_headers.get(
                    "AMOUNTAPPROVEDBYLIFESTAR"
                )
                formula = None
                for row_number in range(
                    formula_sheet.max_row,
                    2,
                    -1
                ):
                    description = str(
                        formula_sheet.cell(
                            row=row_number,
                            column=formula_description_column
                        ).value or ""
                    ).strip().casefold()
                    if description in {
                        "total",
                        "total approved amount"
                    }:
                        formula = formula_sheet.cell(
                            row=row_number,
                            column=formula_amount_column
                        ).value
                        break
                if isinstance(formula, str) and formula.startswith("="):
                    def parse_amount(value):
                        if value is None or str(value).strip() == "":
                            return None
                        try:
                            amount = Decimal(
                                str(value)
                                .replace("$", "")
                                .replace(",", "")
                                .strip()
                            )
                        except InvalidOperation:
                            return None
                        return amount if amount.is_finite() else None

                    def get_formula_amount(cell_reference):
                        column = re.match(
                            r"[A-Z]+",
                            cell_reference,
                            re.IGNORECASE
                        ).group(0).upper()
                        source_row = int(re.search(
                            r"\d+",
                            cell_reference
                        ).group(0))
                        cached_value = worksheet.cell(
                            row=source_row,
                            column=worksheet[column + "1"].column
                        ).value
                        parsed_value = parse_amount(cached_value)
                        source_formula = formula_sheet.cell(
                            row=source_row,
                            column=worksheet[column + "1"].column
                        ).value
                        multiplication = re.fullmatch(
                            r"=ROUND\(\s*([A-Z]{1,3}\d+)\s*\*\s*"
                            r"([A-Z]{1,3}\d+)\s*,\s*2\s*\)",
                            str(source_formula or ""),
                            re.IGNORECASE
                        )
                        if multiplication is None:
                            multiplication = re.fullmatch(
                                r"=\s*([A-Z]{1,3}\d+)\s*\*\s*"
                                r"([A-Z]{1,3}\d+)\s*",
                                str(source_formula or ""),
                                re.IGNORECASE
                            )
                        if multiplication is None:
                            return parsed_value

                        left_reference, right_reference = (
                            multiplication.groups()
                        )
                        operands = []
                        for reference_cell in (
                            left_reference,
                            right_reference
                        ):
                            reference_column = re.match(
                                r"[A-Z]+",
                                reference_cell,
                                re.IGNORECASE
                            ).group(0).upper()
                            reference_row = int(re.search(
                                r"\d+",
                                reference_cell
                            ).group(0))
                            operands.append(parse_amount(
                                worksheet.cell(
                                    row=reference_row,
                                    column=worksheet[
                                        reference_column + "1"
                                    ].column
                                ).value
                            ))
                        if any(operand is None for operand in operands):
                            return None
                        return (
                            operands[0] * operands[1]
                        ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

                    referenced_values = []
                    for reference in re.findall(
                        r"\b([A-Z]{1,3}\d+)"
                        r"(?::([A-Z]{1,3}\d+))?",
                        formula
                    ):
                        start_ref, end_ref = reference
                        if end_ref:
                            start_col = re.match(
                                r"[A-Z]+", start_ref
                            ).group(0)
                            end_col = re.match(
                                r"[A-Z]+", end_ref
                            ).group(0)
                            start_row = int(re.search(
                                r"\d+", start_ref
                            ).group(0))
                            end_row = int(re.search(
                                r"\d+", end_ref
                            ).group(0))
                            if start_col == end_col:
                                amount_col = worksheet[start_col + "1"].column
                                for source_row in range(
                                    start_row,
                                    end_row + 1
                                ):
                                    value = worksheet.cell(
                                        row=source_row,
                                        column=amount_col
                                    ).value
                                    resolved_value = (
                                        parse_amount(value)
                                        if value is not None
                                        else get_formula_amount(
                                            start_col + str(source_row)
                                        )
                                    )
                                    if resolved_value is not None:
                                        referenced_values.append(
                                            resolved_value
                                        )
                        else:
                            amount_col = re.match(
                                r"[A-Z]+", start_ref
                            ).group(0)
                            source_row = int(re.search(
                                r"\d+", start_ref
                            ).group(0))
                            amount_col_number = worksheet[
                                amount_col + "1"
                            ].column
                            value = worksheet.cell(
                                row=source_row,
                                column=amount_col_number
                            ).value
                            resolved_value = (
                                parse_amount(value)
                                if value is not None
                                else get_formula_amount(start_ref)
                            )
                            if resolved_value is not None:
                                referenced_values.append(resolved_value)
                    matched_amount = (
                        sum(referenced_values, Decimal("0"))
                        if referenced_values
                        else matched_amount
                    )
            finally:
                formula_workbook.close()
        if matched_amount not in (None, 0, ""):
            return matched_amount
        if has_numeric_detail_amount and detail_total != 0:
            return float(detail_total)
        for row_number in range(worksheet.max_row, 2, -1):
            amount_value = worksheet.cell(
                row=row_number,
                column=approved_amount_column
            ).value
            if amount_value is None or str(amount_value).strip() == "":
                continue
            try:
                amount_value = Decimal(
                    str(amount_value)
                    .replace("$", "")
                    .replace(",", "")
                    .strip()
                )
            except InvalidOperation:
                continue
            if amount_value.is_finite() and amount_value != 0:
                return float(amount_value)
        if metadata_amount not in (None, 0):
            return metadata_amount
        if matched_amount is not None and str(matched_amount).strip() != "":
            return matched_amount
        if metadata_amount is not None:
            return metadata_amount
        if matched_amount is None or str(matched_amount).strip() == "":
            raise ValueError(
                "Could not find the final approved amount in conversion "
                f"workbook: {conversion_excel_path}"
            )
        return matched_amount
    finally:
        workbook.close()

def update_third_party_approval_received_date(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name,
    conversion_excel_path
):
    conversion_workbook = load_workbook(
        conversion_excel_path,
        read_only=True,
        data_only=True
    )
    try:
        conversion_headers = {
            re.sub(r"[^A-Z0-9]", "", str(cell.value).upper())
            for cell in conversion_workbook.active[2]
            if cell.value is not None
        }
        if "APPROVALRECEIVEDDATE" not in conversion_headers:
            return None
    finally:
        conversion_workbook.close()

    keep_vba = os.path.splitext(tracker_path)[1].casefold() == ".xlsm"
    workbook = load_workbook(tracker_path, keep_vba=keep_vba)
    date_column = None
    memo_column = None
    current_date = datetime.now().date()
    try:
        worksheet = workbook[sheet_name]
        for values in worksheet.iter_rows(
            min_row=1,
            max_row=min(worksheet.max_row or 1, 20),
            values_only=True
        ):
            candidate_columns = {}
            for column_number, value in enumerate(values, start=1):
                if value is None:
                    continue
                normalized_header = re.sub(
                    r"[^A-Z0-9]", "", str(value).upper()
                )
                if normalized_header in {
                    "APPROVALRECEIVEDDATE",
                    "DEBITMEMO"
                }:
                    candidate_columns[normalized_header] = column_number
            if {
                "APPROVALRECEIVEDDATE",
                "DEBITMEMO"
            }.issubset(candidate_columns):
                date_column = candidate_columns["APPROVALRECEIVEDDATE"]
                memo_column = candidate_columns["DEBITMEMO"]
                break

        if date_column is None or memo_column is None:
            raise ValueError(
                "Could not locate 'Approval Received Date' and 'Debit "
                f"Memo' headers on the same tracker row in {tracker_path}."
            )

        memo_value = worksheet.cell(
            row=row_number,
            column=memo_column
        ).value
        if not debit_memo_names_match(memo_value, debit_memo_name):
            raise RuntimeError(
                f"Tracker row {row_number} in '{sheet_name}' changed "
                "after conversion; Approval Received Date was not saved."
            )

        date_cell = worksheet.cell(row=row_number, column=date_column)
        date_cell.value = current_date
        date_cell.number_format = "mm/dd/yyyy"
        date_font = copy(date_cell.font)
        date_font.sz = 9
        date_cell.font = date_font
        date_alignment = copy(date_cell.alignment)
        date_alignment.horizontal = "center"
        date_alignment.vertical = "center"
        date_cell.alignment = date_alignment
        workbook.save(tracker_path)
    finally:
        workbook.close()

    verification_workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        saved_value = verification_workbook[sheet_name].cell(
            row=row_number,
            column=date_column
        ).value
        saved_date = pd.to_datetime(saved_value, errors="coerce")
        if pd.isna(saved_date) or saved_date.date() != current_date:
            raise RuntimeError(
                f"Could not verify Approval Received Date in "
                f"{sheet_name} row {row_number} of {tracker_path}."
            )
    finally:
        verification_workbook.close()

    return current_date

def get_tracker_type_of_return(tracker_path, sheet_name, row_number, debit_memo_name):
    workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        worksheet = workbook[sheet_name]
        type_column = None
        memo_column = None
        for candidate_row, values in enumerate(
            worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 20),
                values_only=True
            ),
            start=1
        ):
            for column_number, value in enumerate(values, start=1):
                if value is None:
                    continue
                normalized_header = re.sub(
                    r"[^A-Z0-9]", "", str(value).upper()
                )
                if normalized_header == "TYPEOFRETURN":
                    type_column = column_number
                elif normalized_header == "DEBITMEMO":
                    memo_column = column_number
        if type_column is None or memo_column is None:
            raise ValueError(
                "No 'Type of Return' or 'Debit Memo' column found in "
                f"tracker: {tracker_path}"
            )
        memo_value = worksheet.cell(
            row=row_number,
            column=memo_column
        ).value
        if not debit_memo_names_match(memo_value, debit_memo_name):
            raise RuntimeError(
                f"Tracker row {row_number} in '{sheet_name}' changed "
                "after conversion."
            )
        return is_direct_return_type(
            worksheet.cell(
                row=row_number,
                column=type_column
            ).value
        )
    finally:
        workbook.close()

def get_tracker_wholesaler_name(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name
):
    workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        worksheet = workbook[sheet_name]
        header_columns = None
        for _, values in enumerate(
            worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 20),
                values_only=True
            ),
            start=1
        ):
            columns = {}
            for column_number, value in enumerate(values, start=1):
                if value is None:
                    continue
                normalized_header = re.sub(
                    r"[^A-Z0-9]",
                    "",
                    str(value).upper()
                )
                if normalized_header in {"DEBITMEMO", "WHOLESALERNAME"}:
                    columns[normalized_header] = column_number
            if {"DEBITMEMO", "WHOLESALERNAME"}.issubset(columns):
                header_columns = columns
                break

        if header_columns is None:
            raise ValueError(
                "Could not find 'Debit Memo' and 'Wholesaler Name' headers "
                f"on the same row in tracker: {tracker_path}"
            )

        memo_value = worksheet.cell(
            row=row_number,
            column=header_columns["DEBITMEMO"]
        ).value
        if not debit_memo_names_match(memo_value, debit_memo_name):
            raise RuntimeError(
                f"Tracker row {row_number} in '{sheet_name}' changed "
                "before reading its Wholesaler Name."
            )

        wholesaler_name = worksheet.cell(
            row=row_number,
            column=header_columns["WHOLESALERNAME"]
        ).value
        if wholesaler_name is None or not str(wholesaler_name).strip():
            raise ValueError(
                f"Wholesaler Name is blank for debit memo "
                f"{debit_memo_name!r} in tracker row {row_number} "
                f"of '{sheet_name}'."
            )
        return str(wholesaler_name).strip()
    finally:
        workbook.close()

def update_tracker_amount(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name,
    approved_amount,
    amount_header="Approved Amount"
):
    keep_vba = os.path.splitext(tracker_path)[1].casefold() == ".xlsm"
    workbook = load_workbook(tracker_path, keep_vba=keep_vba)
    try:
        worksheet = workbook[sheet_name]
        approved_amount_column = None
        memo_column = None
        normalized_amount_header = re.sub(
            r"[^A-Z0-9]", "", amount_header.upper()
        )
        for candidate_row, values in enumerate(
            worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 20),
                values_only=True
            ),
            start=1
        ):
            for column_number, value in enumerate(values, start=1):
                if value is None:
                    continue
                normalized_header = re.sub(
                    r"[^A-Z0-9]", "", str(value).upper()
                )
                if normalized_header == normalized_amount_header:
                    approved_amount_column = column_number
                elif normalized_header == "DEBITMEMO":
                    memo_column = column_number

        if approved_amount_column is None:
            raise ValueError(
                f"No '{amount_header}' column found in tracker: "
                f"{tracker_path}"
            )
        if memo_column is None:
            raise ValueError(
                "No 'Debit Memo' column found in tracker: "
                f"{tracker_path}"
            )

        memo_value = worksheet.cell(
            row=row_number,
            column=memo_column
        ).value
        if not debit_memo_names_match(memo_value, debit_memo_name):
            raise RuntimeError(
                f"Tracker row {row_number} in '{sheet_name}' changed "
                f"after conversion; '{amount_header}' was not saved."
            )

        approved_amount_cell = worksheet.cell(
            row=row_number,
            column=approved_amount_column
        )
        numeric_amount = Decimal(
            str(approved_amount).replace("$", "").replace(",", "").strip()
        )
        if not numeric_amount.is_finite():
            raise ValueError(
                f"Invalid amount for tracker column '{amount_header}': "
                f"{approved_amount!r}"
            )
        approved_amount_cell.value = float(
            numeric_amount.quantize(Decimal("0.01"))
        )
        approved_amount_cell.number_format = "$#,##0.00"
        approved_amount_font = copy(approved_amount_cell.font)
        approved_amount_font.sz = 9
        approved_amount_cell.font = approved_amount_font
        approved_amount_alignment = copy(approved_amount_cell.alignment)
        approved_amount_alignment.horizontal = "center"
        approved_amount_alignment.vertical = "center"
        approved_amount_cell.alignment = approved_amount_alignment
        workbook.save(tracker_path)
    finally:
        workbook.close()

    verification_workbook = load_workbook(
        tracker_path,
        read_only=True,
        data_only=True
    )
    try:
        saved_value = verification_workbook[sheet_name].cell(
            row=row_number,
            column=approved_amount_column
        ).value
        if (
            saved_value is None
            or Decimal(str(saved_value))
            != numeric_amount.quantize(Decimal("0.01"))
        ):
            raise RuntimeError(
                f"Could not verify '{amount_header}' in "
                f"{sheet_name} row {row_number} of {tracker_path}."
            )
    finally:
        verification_workbook.close()

def update_third_party_approved_amount(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name,
    conversion_excel_path
):
    conversion_workbook = load_workbook(
        conversion_excel_path,
        read_only=True,
        data_only=True
    )
    try:
        conversion_headers = {
            re.sub(r"[^A-Z0-9]", "", str(cell.value).upper())
            for cell in conversion_workbook.active[2]
            if cell.value is not None
        }
        if "APPROVALRECEIVEDDATE" not in conversion_headers:
            return None
    finally:
        conversion_workbook.close()

    approved_total = Decimal(
        str(get_last_total_approved_amount(conversion_excel_path))
    )
    if not approved_total.is_finite():
        raise ValueError(
            "The total approved amount is invalid in "
            f"{conversion_excel_path}"
        )
    if approved_total <= Decimal("15.00"):
        return None

    update_tracker_amount(
        tracker_path,
        sheet_name,
        row_number,
        debit_memo_name,
        approved_total
    )
    return approved_total

def update_third_party_low_credit_denied_amount(
    tracker_path,
    sheet_name,
    row_number,
    debit_memo_name,
    conversion_excel_path
):
    conversion_workbook = load_workbook(
        conversion_excel_path,
        read_only=True,
        data_only=True
    )
    try:
        conversion_sheet = conversion_workbook.active
        conversion_headers = {
            re.sub(r"[^A-Z0-9]", "", str(cell.value).upper()): cell.column
            for cell in conversion_sheet[2]
            if cell.value is not None
        }
        comments_column = conversion_headers.get("CUSTOMERCOMMENTS")
        customer_comments = []
        if comments_column is not None:
            seen_comments = set()
            for row in conversion_sheet.iter_rows(
                min_row=3,
                min_col=comments_column,
                max_col=comments_column,
                values_only=True
            ):
                comment = str(row[0] or "").strip()
                normalized_comment = re.sub(
                    r"\s+",
                    " ",
                    comment
                ).strip().casefold()
                if (
                    comment
                    and normalized_comment not in {
                        "nan",
                        "none",
                        "nat",
                        "n/a",
                        "#n/a"
                    }
                    and normalized_comment not in seen_comments
                ):
                    seen_comments.add(normalized_comment)
                    customer_comments.append(comment)
    finally:
        conversion_workbook.close()

    approved_total = Decimal(
        str(get_last_total_approved_amount(conversion_excel_path))
    )
    if not approved_total.is_finite():
        raise ValueError(
            "The total approved amount is invalid in "
            f"{conversion_excel_path}"
        )
    print(
        f"[Tracker] Read Amount approved by Lifestar total for "
        f"{debit_memo_name}: ${approved_total:,.2f}."
    )
    if approved_total >= THIRD_PARTY_MINIMUM_CREDIT:
        print(
            f"[Tracker] Not writing Denied under $15.00 for "
            f"{debit_memo_name}: total is at least $15.00."
        )
        return None

    if approved_total != Decimal("0.00"):
        update_tracker_amount(
            tracker_path,
            sheet_name,
            row_number,
            debit_memo_name,
            approved_total,
            amount_header="Denied under $25.00"
        )
    else:
        print(
            f"[Tracker] Skipping Denied under $25.00 update for "
            f"{debit_memo_name}: approved total is $0.00."
        )

    if approved_total < THIRD_PARTY_MINIMUM_CREDIT:
        is_zero_approved_total = approved_total == Decimal("0.00")
        if is_zero_approved_total and comments_column is None:
            raise ValueError(
                "Could not find 'Customer Comments' in conversion "
                f"workbook: {conversion_excel_path}"
            )
        if not is_zero_approved_total:
            customer_comments = [THIRD_PARTY_LOW_CREDIT_COMMENT]

        keep_vba = os.path.splitext(tracker_path)[1].casefold() == ".xlsm"
        workbook = load_workbook(tracker_path, keep_vba=keep_vba)
        remarks_column = None
        memo_column = None
        try:
            worksheet = workbook[sheet_name]
            for values in worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 20),
                values_only=True
            ):
                candidate_columns = {}
                for column_number, value in enumerate(values, start=1):
                    if value is None:
                        continue
                    normalized_header = re.sub(
                        r"[^A-Z0-9]", "", str(value).upper()
                    )
                    if normalized_header in {"REMARKS", "DEBITMEMO"}:
                        candidate_columns[normalized_header] = column_number
                if {"REMARKS", "DEBITMEMO"}.issubset(candidate_columns):
                    remarks_column = candidate_columns["REMARKS"]
                    memo_column = candidate_columns["DEBITMEMO"]
                    break

            if remarks_column is None or memo_column is None:
                raise ValueError(
                    "Could not locate 'Remarks' and 'Debit Memo' headers "
                    f"on the same tracker row in {tracker_path}."
                )
            memo_value = worksheet.cell(
                row=row_number,
                column=memo_column
            ).value
            if not debit_memo_names_match(memo_value, debit_memo_name):
                raise RuntimeError(
                    f"Tracker row {row_number} in '{sheet_name}' changed "
                    "after conversion; Remarks were not saved."
                )

            remarks_cell = worksheet.cell(
                row=row_number,
                column=remarks_column
            )
            generic_comment = re.sub(
                r"\s+",
                " ",
                THIRD_PARTY_LOW_CREDIT_COMMENT
            ).strip().casefold()
            existing_lines = [
                line.strip()
                for line in str(remarks_cell.value or "").splitlines()
                if (
                    line.strip()
                    and re.sub(r"\s+", " ", line).strip().casefold()
                    != generic_comment
                )
            ]
            existing_comments = {
                re.sub(r"\s+", " ", line).strip().casefold()
                for line in existing_lines
            }
            comments_to_add = [
                comment for comment in customer_comments
                if re.sub(r"\s+", " ", comment).strip().casefold()
                not in existing_comments
            ]
            updated_remarks = (
                "\n".join(existing_lines + comments_to_add)
                if is_zero_approved_total
                else THIRD_PARTY_LOW_CREDIT_COMMENT
            )
            remarks_cell.value = updated_remarks
            remarks_font = copy(remarks_cell.font)
            remarks_font.sz = 9
            remarks_cell.font = remarks_font
            remarks_alignment = copy(remarks_cell.alignment)
            remarks_alignment.horizontal = "left"
            remarks_alignment.vertical = "center"
            remarks_cell.alignment = remarks_alignment
            saved_remarks = remarks_cell.value
            workbook.save(tracker_path)
        finally:
            workbook.close()

        verification_workbook = load_workbook(
            tracker_path,
            read_only=True,
            data_only=True
        )
        try:
            saved_value = verification_workbook[sheet_name].cell(
                row=row_number,
                column=remarks_column
            ).value
            if saved_value != saved_remarks:
                raise RuntimeError(
                    f"Could not verify Remarks in {sheet_name} row "
                    f"{row_number} of {tracker_path}."
                )
        finally:
            verification_workbook.close()

        if is_zero_approved_total:
            print(
                f"[Tracker] Updated Remarks for {debit_memo_name} using "
                "processed Customer Comments."
            )
        else:
            print(
                f"[Tracker] Added the under-$15 denial remark for "
                f"{debit_memo_name}."
            )

    return approved_total if approved_total != Decimal("0.00") else None

def extract_page_text(page, layout=False):
    text = page.extract_text(layout=layout)
    if text and text.strip():
        return text

    cached_text = getattr(page, "_ocr_text_cache", None)
    if cached_text is not None:
        return cached_text

    try:
        import pytesseract
    except ImportError as error:
        raise RuntimeError(
            "This PDF page has no embedded text. Install pytesseract and "
            "the Tesseract OCR application to read scanned or outlined text."
        ) from error

    tesseract_command = (
        os.environ.get("TESSERACT_CMD")
        or shutil.which("tesseract")
        or r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    )
    if not os.path.isfile(tesseract_command) and not shutil.which(tesseract_command):
        raise RuntimeError(
            "This PDF page has no embedded text and Tesseract OCR was not "
            "found. Install Tesseract or set the TESSERACT_CMD environment variable."
        )
    pytesseract.pytesseract.tesseract_cmd = tesseract_command

    print("[PDF OCR] No embedded text found; running OCR on this page.")
    image = page.to_image(resolution=300).original
    text = pytesseract.image_to_string(image, config="--psm 6")
    page._ocr_text_cache = text
    if text.strip():
        print("[PDF OCR] Recognized page text:")
        print(text)
    else:
        print("[PDF OCR] No text could be recognized on this page.")
    return text

def round_money(value):
    try:
        return float(
            Decimal(str(value)).quantize(
                Decimal("0.01"),
                rounding=ROUND_HALF_UP
            )
        )
    except (InvalidOperation, TypeError, ValueError):
        return value

def multiply_money(unit_price, quantity):
    try:
        product = Decimal(str(unit_price)) * Decimal(str(quantity))
        if not product.is_finite():
            return ""
        return float(
            product.quantize(
                Decimal("0.01"),
                rounding=ROUND_HALF_UP
            )
        )
    except (InvalidOperation, TypeError, ValueError):
        return ""

def customer_unit_costs(frame):
    unit_costs = pd.Series(float("nan"), index=frame.index, dtype=float)
    for column in ("UNIT COST", "UNIT_PRICE"):
        if column in frame.columns:
            values = pd.to_numeric(
                frame[column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            )
            unit_costs = values.combine_first(unit_costs)
    return unit_costs

def approved_line_amount(unit_price, quantity, customer_unit_cost=None):
    try:
        price_value = Decimal(str(unit_price))
        quantity_value = Decimal(str(quantity))
        if not price_value.is_finite() or not quantity_value.is_finite():
            return ""
        if customer_unit_cost is not None and not pd.isna(customer_unit_cost):
            customer_cost_value = Decimal(str(customer_unit_cost))
            if (
                customer_cost_value.is_finite()
                and price_value == customer_cost_value
            ):
                return float(price_value * quantity_value)
    except (InvalidOperation, TypeError, ValueError):
        pass
    return multiply_money(unit_price, quantity)

def sum_approved_amounts(values):
    total = Decimal("0")
    for value in values:
        if pd.isna(value) or str(value).strip() == "":
            continue
        try:
            amount = Decimal(str(value).replace("$", "").replace(",", "").strip())
            if amount.is_finite():
                total += amount
        except (InvalidOperation, TypeError, ValueError):
            continue
    return float(total)

def calculate_export_rounding_difference(frame, product_rows, claimed_column):
    def numeric_column(column):
        if column not in frame.columns:
            return pd.Series(float("nan"), index=frame.index, dtype=float)
        return pd.to_numeric(
            frame[column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        )

    unit_prices = numeric_column("Unit Price approved by Lifestar").fillna(0)
    quantities = numeric_column("Quantity").fillna(0)
    unit_costs = pd.Series(float("nan"), index=frame.index, dtype=float)
    for column in ("UNIT COST", "UNIT_PRICE"):
        if column in frame.columns:
            unit_costs = unit_costs.combine_first(numeric_column(column))
    approved_amounts = numeric_column("Amount approved by Lifestar").fillna(0)
    denied_amounts = numeric_column("Denied").fillna(0)
    variance_amounts = numeric_column("Price Variance").fillna(0)
    claimed_amounts = numeric_column(claimed_column).fillna(0)

    matching_price_rows = (
        product_rows
        & unit_costs.notna()
        & unit_prices.eq(unit_costs)
    )
    exported_approved_amounts = pd.Series(
        [
            multiply_money(unit_price, quantity)
            for unit_price, quantity in zip(unit_prices, quantities)
        ],
        index=frame.index,
        dtype=float
    )
    approved_amounts.loc[matching_price_rows] = (
        exported_approved_amounts.loc[matching_price_rows]
    )
    claimed_amounts.loc[matching_price_rows] = (
        exported_approved_amounts.loc[matching_price_rows]
    )
    denied_amounts.loc[matching_price_rows] = claimed_amounts.loc[
        matching_price_rows
    ].where(unit_prices.loc[matching_price_rows].eq(0), 0)
    variance_amounts.loc[matching_price_rows] = 0

    reconciliation_total = sum_approved_amounts([
        sum_approved_amounts(approved_amounts.loc[product_rows]),
        sum_approved_amounts(denied_amounts.loc[product_rows]),
        sum_approved_amounts(variance_amounts.loc[product_rows])
    ])
    claimed_total = sum_approved_amounts(claimed_amounts.loc[product_rows])
    rounding_difference = round_money(
        claimed_total - reconciliation_total
    )
    print(
        "[ROUNDING DEBUG] Export calculation details: "
        f"product_rows={int(product_rows.sum())}, "
        f"matching_price_rows={int(matching_price_rows.sum())}, "
        f"claimed_total={claimed_total:.2f}, "
        f"approved_total="
        f"{sum_approved_amounts(approved_amounts.loc[product_rows]):.2f}, "
        f"denied_total="
        f"{sum_approved_amounts(denied_amounts.loc[product_rows]):.2f}, "
        f"price_variance_total="
        f"{sum_approved_amounts(variance_amounts.loc[product_rows]):.2f}, "
        f"reconciliation_total={reconciliation_total:.2f}, "
        f"rounding_difference={rounding_difference:.2f}"
    )
    return rounding_difference

def parse_date_value(value):
    if value is None or pd.isna(value):
        return pd.NaT

    if pd.api.types.is_number(value):
        if value <= 0:
            return pd.NaT
        parsed_date = pd.to_datetime(
            value,
            unit="D",
            origin="1899-12-30",
            errors="coerce"
        )
    else:
        date_text = str(value).strip()
        if not date_text:
            return pd.NaT

        date_formats = (
            "%m/%d/%Y",
            "%m/%d/%y",
            "%m-%d-%Y",
            "%m-%d-%y",
            "%Y-%m-%d",
            "%Y/%m/%d",
            "%Y%m%d",
        )
        parsed_date = pd.NaT
        for date_format in date_formats:
            parsed_date = pd.to_datetime(
                date_text,
                format=date_format,
                errors="coerce"
            )
            if not pd.isna(parsed_date):
                break

        if pd.isna(parsed_date):
            day_first_match = re.match(
                r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$",
                date_text
            )
            if day_first_match and int(day_first_match.group(1)) > 12:
                day_first_format = (
                    "%d/%m/%Y"
                    if len(day_first_match.group(3)) == 4
                    else "%d/%m/%y"
                )
                normalized_date_text = date_text.replace("-", "/")
                parsed_date = pd.to_datetime(
                    normalized_date_text,
                    format=day_first_format,
                    errors="coerce"
                )
            else:
                parsed_date = pd.to_datetime(date_text, errors="coerce")

    if pd.isna(parsed_date):
        return pd.NaT
    if parsed_date.tz is not None:
        parsed_date = parsed_date.tz_localize(None)
    return parsed_date.normalize()

def set_excel_date(cell, value):
    if value is None or pd.isna(value) or not str(value).strip():
        cell.value = ""
        return

    parsed_date = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed_date):
        print(f"Could not convert {cell.coordinate} value to a date: {value!r}")
        return

    cell.value = datetime(
        parsed_date.year,
        parsed_date.month,
        parsed_date.day
    )
    cell.number_format = "mm/dd/yyyy"

def sum_money(values):
    total = Decimal("0")
    for value in values:
        if pd.isna(value) or str(value).strip() == "":
            continue
        try:
            total += Decimal(str(value).replace("$", "").replace(",", "").strip())
        except (InvalidOperation, TypeError, ValueError):
            continue
    return round_money(total)

# PATHS
PDF_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf"
EXCEL_DIR = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\excel"
LOOKUP_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Contract_Pricing.xlsx"
SALES_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Sales_Data.xlsx"
BOOK2_FILE = os.path.join(PDF_DIR, "Book2.xlsx")
MCKESSON_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Mckesson_SalesData.xlsx"
CENCORA_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cencora_SalesData.xlsx"
OTB_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\OTB.xlsx"
STANDARD_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Standard_Pricing.xlsx"
DOSAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Dosage_information.xlsx"
COLD_STORAGE_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cold_Storage.xlsx"
CARDINAL_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Cardinal_SalesData.xlsx"
PREFIX_FILE = r"C:\Users\admin\Downloads\Conversion of pdf to excel\ai_pharma\pdf\Prefix.xlsx"
NETWORK_SHARE_PATH = r"\\192.168.40.100\Lifestar Team\Expired Returns"
DEBIT_MEMO_PDF_SOURCE_PATH = (
    r"\\192.168.40.100\Lifestar Team\Expired Returns\Debit Memo Copy"
)
os.makedirs(EXCEL_DIR, exist_ok=True)
single_pdf_path = os.environ.get("AI_PHARMA_SINGLE_PDF")
debit_memos_to_fetch = []
tracker_path_to_reopen = None
tracker_records_by_name = {}
if os.environ.get("AI_PHARMA_VPN_STATUS_REPORTED") != "1":
    vpn_connected = report_globalprotect_status()
    if vpn_connected:
        use_daily_backup = False
        current_returns_path = find_current_month_returns_tracker(
            NETWORK_SHARE_PATH,
            use_daily_backup=use_daily_backup
        )
        tracker_path_to_reopen = current_returns_path
        if use_daily_backup:
            print(
                f"[VPN] Using Daily Backup tracker: {current_returns_path}"
            )
        tracker_lock_path = os.path.join(
            os.path.dirname(current_returns_path),
            "~$" + os.path.basename(current_returns_path)
        )
        if os.path.exists(tracker_lock_path):
            raise SystemExit(
                "Somebody is using the tracker. Try later."
            )
        print(f"[VPN] Opening current-month tracker: {current_returns_path}")
        try:
            os.startfile(current_returns_path)
        except OSError as error:
            raise OSError(
                f"Could not open network tracker {current_returns_path}: {error}"
            ) from error

        type_of_return_options = {
            "1": "DC",
            "2": "DIRECT",
            "3": "THIRD-PARTY"
        }
        print("Select Type of Return:")
        print("  1. DC")
        print("  2. DIRECT")
        print("  3. THIRD-PARTY")
        type_of_return_selection = input(
            "Enter 1, 2, or 3 (or the type name): "
        ).strip().upper()
        selected_type_of_return = type_of_return_options.get(
            type_of_return_selection,
            type_of_return_selection.replace(" ", "-")
        )
        if selected_type_of_return not in {
            "DC",
            "DIRECT",
            "THIRD-PARTY"
        }:
            raise SystemExit(
                "Select DC, DIRECT, or THIRD-PARTY for Type of Return."
            )
        print(
            "[Tracker] Selected Type of Return: "
            f"{selected_type_of_return}"
        )

        processing_mode_options = {
            "1": "single",
            "2": "bulk",
            "SINGLE": "single",
            "SINGLE DEBIT MEMO": "single",
            "BULK": "bulk",
            "BULK PROCESSING": "bulk"
        }
        print("Select Processing Mode:")
        print("  1. Single Debit Memo")
        print("  2. Bulk Processing")
        processing_mode_selection = input(
            "Enter 1 or 2: "
        ).strip().upper()
        processing_mode = processing_mode_options.get(
            processing_mode_selection
        )
        if processing_mode is None:
            raise SystemExit(
                "Select 1 (Single Debit Memo) or 2 (Bulk Processing)."
            )

        debit_memo_name = None
        if processing_mode == "single":
            debit_memo_name = input(
                "Enter 3 or more letters/numbers from the debit memo name: "
            ).strip()
            if not debit_memo_name:
                raise SystemExit(
                    "Enter at least 3 letters or numbers from the "
                    "debit memo name."
                )

        count_text = input(
            "Enter the number of debit memos to process: "
        ).strip()
        try:
            requested_count = int(count_text)
        except ValueError as error:
            raise SystemExit(
                "Enter a whole number greater than zero."
            ) from error
        if requested_count <= 0:
            raise SystemExit("Enter a whole number greater than zero.")
        processor_debit_memos = find_open_unprocessed_debit_memo(
            current_returns_path,
            debit_memo_name,
            requested_count,
            selected_type_of_return
        )
        debit_memos_to_fetch = processor_debit_memos
        if processor_debit_memos and not single_pdf_path:
            copied_pdf_paths = stage_debit_memo_pdfs(
                DEBIT_MEMO_PDF_SOURCE_PATH,
                PDF_DIR,
                processor_debit_memos
            )
            copied_memo_names = {
                normalize_debit_memo_name(os.path.splitext(
                    os.path.basename(path)
                )[0])
                for path in copied_pdf_paths
            }
            debit_memos_to_fetch = [
                record for record in processor_debit_memos
                if any(
                    debit_memo_names_match(record[2], copied_name)
                    for copied_name in copied_memo_names
                )
            ]
            processor_debit_memos = debit_memos_to_fetch
        for tracker_record in processor_debit_memos:
            tracker_records_by_name.setdefault(
                normalize_debit_memo_name(tracker_record[2]),
                tracker_record
            )
        if processor_debit_memos:
            if processing_mode == "single":
                print(
                    f"[Tracker] Debit memo '{debit_memo_name}' with "
                    f"Type of Return '{selected_type_of_return}' found:"
                )
            else:
                print(
                    "[Tracker] Bulk processing open debit memos with "
                    f"Type of Return '{selected_type_of_return}':"
                )
            for index, tracker_record in enumerate(
                processor_debit_memos,
                start=1
            ):
                sheet_name, row_number, listed_memo_name = tracker_record
                print(
                    f"  {index}. {listed_memo_name} "
                    f"({sheet_name}, row {row_number})"
                )
        else:
            if processing_mode == "single":
                print(
                    f"[Tracker] No debit memo '{debit_memo_name}' with "
                    "Status 'Open' and Type of Return "
                    f"'{selected_type_of_return}' found in the tracker."
                )
            else:
                print(
                    "[Tracker] No open debit memos with Type of Return "
                    f"'{selected_type_of_return}' found in the tracker."
                )
        if processor_debit_memos:
            processed_by_name = input(
                "Enter a person's name for the Processed By column "
                "(for example, AM): "
            ).strip()
            if processed_by_name.isdecimal():
                raise SystemExit(
                    "Enter a person's name, not the debit memo count."
                )
            if processed_by_name or selected_type_of_return:
                if processed_by_name:
                    print(
                        f"[Tracker] Applying Processed By "
                        f"'{processed_by_name}' to "
                        f"{len(processor_debit_memos)} listed row(s)."
                    )
                print(
                    f"[Tracker] Applying Type of Return "
                    f"'{selected_type_of_return}' to "
                    f"{len(processor_debit_memos)} listed row(s)."
                )
                input(
                    "Close the tracker in Excel, then press Enter to save "
                    "the selected tracker updates: "
                )
                print("[Tracker] Waiting for Excel to release the tracker.")
                for _ in range(60):
                    if not os.path.exists(tracker_lock_path):
                        break
                    time.sleep(1)
                if os.path.exists(tracker_lock_path):
                    raise SystemExit(
                        "The tracker is still open or in use. Close it and "
                        "try again."
                    )
                if not os.path.isfile(current_returns_path):
                    previous_tracker_path = current_returns_path
                    current_returns_path = find_current_month_returns_tracker(
                        NETWORK_SHARE_PATH,
                        use_daily_backup=use_daily_backup
                    )
                    if not os.path.isfile(current_returns_path):
                        raise FileNotFoundError(
                            "The current-month tracker is unavailable after "
                            f"Excel closed: {current_returns_path}"
                        )

                    refreshed_records = []
                    for _, _, selected_memo_name in processor_debit_memos:
                        refreshed_matches = find_open_unprocessed_debit_memo(
                            current_returns_path,
                            selected_memo_name,
                            requested_count,
                            selected_type_of_return
                        )
                        exact_matches = [
                            record for record in refreshed_matches
                            if normalize_debit_memo_name(record[2])
                            == normalize_debit_memo_name(selected_memo_name)
                        ]
                        if len(exact_matches) != 1:
                            raise RuntimeError(
                                f"Could not uniquely re-match "
                                f"{selected_memo_name} in the refreshed "
                                f"tracker: {current_returns_path}"
                            )
                        refreshed_records.append(exact_matches[0])

                    tracker_path_to_reopen = current_returns_path
                    tracker_lock_path = os.path.join(
                        os.path.dirname(current_returns_path),
                        "~$" + os.path.basename(current_returns_path)
                    )
                    if os.path.exists(tracker_lock_path):
                        raise SystemExit(
                            "The refreshed tracker is open or in use. "
                            "Close it and try again."
                        )
                    processor_debit_memos = refreshed_records
                    debit_memos_to_fetch = refreshed_records
                    tracker_records_by_name.clear()
                    for tracker_record in refreshed_records:
                        tracker_records_by_name.setdefault(
                            normalize_debit_memo_name(tracker_record[2]),
                            tracker_record
                        )
                    print(
                        "[Tracker] The original tracker path disappeared "
                        f"after Excel closed ({previous_tracker_path}); "
                        "continuing with the verified current tracker at "
                        f"{current_returns_path}."
                    )
                updated_count = update_processed_by_for_debit_memos(
                    current_returns_path,
                    debit_memo_name,
                    processor_debit_memos,
                    processed_by_name,
                    selected_type_of_return
                )
                if processed_by_name:
                    print(
                        f"[Tracker] Updated Processed By for "
                        f"{updated_count} listed debit memo row(s)."
                    )
                print(
                    f"[Tracker] Updated Type of Return to "
                    f"'{selected_type_of_return}' for "
                    f"{updated_count} listed debit memo row(s)."
                )
                print(
                    "[Tracker] The tracker will reopen after PDF processing."
                )
            else:
                print("[Tracker] Processed By update skipped.")

if not single_pdf_path and not debit_memos_to_fetch:
    raise FileNotFoundError(
        "No debit memo PDFs are available to process from the tracker."
    )

pdf_files = [
    file for file in os.listdir(PDF_DIR)
    if not file.startswith("~$") and file.lower().endswith(".pdf")
]
if not pdf_files:
    raise FileNotFoundError(
        f"No PDF files found in the configured input folder: {PDF_DIR}"
    )
if single_pdf_path:
    requested_pdf_path = os.path.normcase(os.path.abspath(single_pdf_path))
    pdf_files = [
        file for file in pdf_files
        if os.path.normcase(os.path.abspath(os.path.join(PDF_DIR, file)))
        == requested_pdf_path
    ]
    if not pdf_files:
        raise FileNotFoundError(
            f"The requested PDF is not in the configured input folder: "
            f"{single_pdf_path}"
        )
else:
    failed_pdfs = []
    script_path = os.path.abspath(__file__)
    for file in pdf_files:
        pdf_path = os.path.join(PDF_DIR, file)
        child_environment = os.environ.copy()
        child_environment.pop("AI_PHARMA_TRACKER_WHOLESALER_NAME", None)
        child_environment["AI_PHARMA_SINGLE_PDF"] = pdf_path
        child_environment["AI_PHARMA_VPN_STATUS_REPORTED"] = "1"
        pdf_memo_name = os.path.splitext(file)[0]
        tracker_record = tracker_records_by_name.get(
            normalize_debit_memo_name(pdf_memo_name)
        )
        if tracker_record is None:
            tracker_record = next(
                (
                    record
                    for normalized_name, record in tracker_records_by_name.items()
                    if debit_memo_names_match(normalized_name, pdf_memo_name)
                ),
                None
            )
        if tracker_path_to_reopen and not tracker_record:
            raise RuntimeError(
                f"Could not match processed PDF '{file}' to a selected "
                "tracker row; refusing to process without tracker metadata."
            )
        if tracker_path_to_reopen and tracker_record:
            tracker_sheet_name, tracker_row_number, tracker_memo_name = (
                tracker_record
            )
            tracker_wholesaler_name = get_tracker_wholesaler_name(
                tracker_path_to_reopen,
                tracker_sheet_name,
                tracker_row_number,
                tracker_memo_name
            )
            child_environment[
                "AI_PHARMA_TRACKER_WHOLESALER_NAME"
            ] = tracker_wholesaler_name
        output_prefix = os.path.splitext(file)[0]
        if not output_prefix.upper().startswith("DM#"):
            output_prefix = f"DM#{output_prefix}"
        output_prefix = f"{output_prefix}- Processed File"
        previous_output_times = {}
        if tracker_path_to_reopen and tracker_record:
            with os.scandir(EXCEL_DIR) as entries:
                for entry in entries:
                    if (
                        entry.is_file()
                        and entry.name.startswith(output_prefix)
                        and entry.name.lower().endswith(".xlsx")
                    ):
                        previous_output_times[entry.path] = (
                            entry.stat().st_mtime_ns
                        )
        print(f"\nStarting conversion for {file}", flush=True)
        result = subprocess.run(
            [sys.executable, script_path],
            env=child_environment,
            check=False
        )
        if tracker_path_to_reopen and tracker_record:
            output_saved = result.returncode == 0
            conversion_excel_path = None
            if not output_saved:
                with os.scandir(EXCEL_DIR) as entries:
                    for entry in entries:
                        if (
                            entry.is_file()
                            and entry.name.startswith(output_prefix)
                            and entry.name.lower().endswith(".xlsx")
                        ):
                            previous_time = previous_output_times.get(
                                entry.path
                            )
                            if (
                                previous_time is None
                                or entry.stat().st_mtime_ns > previous_time
                            ):
                                output_saved = True
                                conversion_excel_path = entry.path
                                break
            if output_saved and conversion_excel_path is None:
                matching_paths = [
                    os.path.join(EXCEL_DIR, entry.name)
                    for entry in os.scandir(EXCEL_DIR)
                    if (
                        entry.is_file()
                        and entry.name.startswith(output_prefix)
                        and entry.name.lower().endswith(".xlsx")
                    )
                ]
                if matching_paths:
                    conversion_excel_path = max(
                        matching_paths,
                        key=os.path.getmtime
                    )
            if output_saved:
                sheet_name, row_number, debit_memo_name = tracker_record
                approval_date = update_sent_for_approval_date(
                    tracker_path_to_reopen,
                    sheet_name,
                    row_number,
                    debit_memo_name
                )
                is_direct_return = get_tracker_type_of_return(
                    tracker_path_to_reopen,
                    sheet_name,
                    row_number,
                    debit_memo_name
                )
                if is_direct_return:
                    if conversion_excel_path is None:
                        raise RuntimeError(
                            "Could not locate the conversion workbook for "
                            f"{debit_memo_name}; Approved Amount was not saved."
                        )
                    approved_amount = get_last_total_approved_amount(
                        conversion_excel_path
                    )
                    update_tracker_amount(
                        tracker_path_to_reopen,
                        sheet_name,
                        row_number,
                        debit_memo_name,
                        approved_amount
                    )
                    print(
                        f"[Tracker] Updated Approved Amount for "
                        f"{debit_memo_name} to {approved_amount}."
                    )
                if conversion_excel_path is not None:
                    if not is_direct_return:
                        third_party_approved_amount = (
                            update_third_party_approved_amount(
                                tracker_path_to_reopen,
                                sheet_name,
                                row_number,
                                debit_memo_name,
                                conversion_excel_path
                            )
                        )
                        if third_party_approved_amount is not None:
                            print(
                                f"[Tracker] Updated Approved Amount for "
                                f"{debit_memo_name} to "
                                f"${third_party_approved_amount:,.2f}."
                            )
                    approval_received_date = (
                        update_third_party_approval_received_date(
                            tracker_path_to_reopen,
                            sheet_name,
                            row_number,
                            debit_memo_name,
                            conversion_excel_path
                        )
                    )
                    if approval_received_date is not None:
                        print(
                            f"[Tracker] Updated Approval Received Date for "
                            f"{debit_memo_name} to "
                            f"{approval_received_date.strftime('%m/%d/%Y')}."
                        )
                    if not is_direct_return:
                        third_party_denied_amount = (
                            update_third_party_low_credit_denied_amount(
                                tracker_path_to_reopen,
                                sheet_name,
                                row_number,
                                debit_memo_name,
                                conversion_excel_path
                            )
                        )
                        if third_party_denied_amount is not None:
                            print(
                                f"[Tracker] Updated Denied under $25.00 for "
                                f"{debit_memo_name} to "
                                f"${third_party_denied_amount:,.2f}."
                            )
                print(
                    f"[Tracker] Updated Sent for Approval Date for "
                    f"{debit_memo_name} to "
                    f"{approval_date.strftime('%m/%d/%Y')} "
                    "and Status according to Type of Return "
                    f"({sheet_name}, row {row_number})."
                )
        if result.returncode != 0:
            failed_pdfs.append(file)
            print(
                f"Conversion failed for {file} "
                f"(exit code {result.returncode})"
            )

    if tracker_path_to_reopen:
        print(
            f"[VPN] Reopening updated tracker: {tracker_path_to_reopen}"
        )
        try:
            os.startfile(tracker_path_to_reopen)
        except OSError as error:
            raise OSError(
                f"Could not reopen network tracker "
                f"{tracker_path_to_reopen}: {error}"
            ) from error

    if failed_pdfs:
        raise SystemExit(
            "One or more PDFs failed to convert: "
            + ", ".join(failed_pdfs)
        )
    raise SystemExit(0)
# FUNCTIONS
def extract_prefix_from_filename(file_name):
    try:
        # CLEAN FILE NAME
        file_name = (
            str(file_name)
            .upper()
            .replace(".PDF", "")
            .strip()
        )

        print(f"\nProcessing File : {file_name}")
        # REMOVE DM#
        cleaned_name = re.sub(
            r'^DM#',
            '',
            file_name
        )
        
        # PREFIX PATTERNS
        prefix_patterns = [
            # NUMERIC PREFIX
            # Example : 0536151674
            r'^(\d{3})',
            # LETTER PREFIX FOLLOWED BY A DIGIT
            # Example : IHS1026763
            r'^([A-Z]{2,5}\d)',
            # LETTER PREFIX
            # Example : CVS261300438513
            # Example : CHI0226138015
            # Example : PMR0426479938
            r'^([A-Z]{2,5})',
        ]
        # EXTRACT PREFIX
        for pattern in prefix_patterns:
            match = re.match(pattern, cleaned_name)
            if match:
                prefix = match.group(1).strip()
                print(f"Extracted Prefix : {prefix}")
                return prefix
        print("Prefix not found")
        return ""
    except Exception as e:
        print(
            f"Error extracting prefix : {e}"
        )
        return ""



def get_group_from_prefix(prefix):
    try:
        if prefix is None:
            return {}

        prefix = str(prefix).strip().upper()

        if not prefix or prefix in ("NAN", "NONE"):
            return {}

        # Normalize prefixes in the Excel sheet
        available_prefixes = (
            prefix_df["Prefix"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # Try the most specific configured prefix first, then fall back to
        # shorter prefixes so numeric DM prefixes can resolve to six digits.
        prefix_lengths = [6, 5, 4, 3, 2]

        for length in prefix_lengths:
            if len(prefix) < length:
                continue

            current_prefix = prefix[:length]
            match = prefix_df[available_prefixes == current_prefix]

            if not match.empty:
                row = match.iloc[0]

                result = {
                    "Group": str(row.get("Group", "")).strip()
                    if row.get("Group") is not None else "",
                    "Pricing": str(row.get("Pricing", "")).strip()
                    if row.get("Pricing") is not None else "",
                    "Type of Customer": str(
                        row.get("Type of Customer", "")
                    ).strip()
                    if row.get("Type of Customer") is not None else ""
                }

                print(f"Matched Prefix: {current_prefix}")
                print(f"Group: {result['Group']}")
                print(f"Pricing: {result['Pricing']}")
                print(f"Customer Type: {result['Type of Customer']}")

                return result

        # Preserve VAR special handling
        if prefix.startswith("VAR"):
            return {
                "Group": "CLARUSONE SOURCING SERVICES LLP",
                "Pricing": "CLARUSONE SOURCING SERVICES LLP",
                "Type of Customer": ""
            }

        print(f"Prefix not found in sheet: {prefix}")
        return {}

    except Exception as e:
        print("Error in get_group_from_prefix:", e)
        return {}

def get_contract_owner_and_mop(pricing_value, group_value):
    pricing_lines = [
        re.sub(r"^\s*\d+\s*[.)]\s*", "", line).strip()
        for line in str(pricing_value).splitlines()
        if line.strip() and line.strip().lower() not in {"nan", "none"}
    ]
    pricing_lines = [
        line for line in pricing_lines
        if not re.search(
            r"\b(?:IF\s+NOT\s+FOUND|THEN\s+STANDARD)\b",
            line,
            re.IGNORECASE
        )
    ]
    if not pricing_lines:
        return "", ""

    normalized_pricing_lines = [
        re.sub(r"[^A-Z0-9]", "", line.upper())
        for line in pricing_lines
    ]
    if any(
        "TOPCO" in line
        and "DIRECT" in line
        and "INDIRECT" in line
        and "PRICING" in line
        for line in normalized_pricing_lines
    ):
        return "TOPCO", "D,I"
    if any(
        line.startswith("CVS")
        and "DIRECT" in line
        and "INDIRECT" in line
        and "CONTRACT" in line
        and "PRICING" in line
        for line in normalized_pricing_lines
    ):
        return "CVS", "D,I"

    pricing_line = next(
        (
            line
            for line in pricing_lines
            if re.search(
                r"\b(?:INDIRECT\s*/\s*DIRECT|DIRECT\s*/\s*INDIRECT|INDIRECT|DIRECT)\b",
                line,
                re.IGNORECASE
            )
        ),
        pricing_lines[0]
    )
    both_mops_match = re.search(
        r"\b(?:DIRECT\s*/\s*INDIRECT|INDIRECT\s*/\s*DIRECT)\b",
        pricing_line,
        re.IGNORECASE
    )
    mode_match = re.search(r"\b(INDIRECT|DIRECT)\b", pricing_line, re.IGNORECASE)
    mop = (
        "B"
        if both_mops_match
        else mode_match.group(1)[0].upper() if mode_match else ""
    )
    if mode_match:
        owner_text = re.sub(
            r"\b(?:CONTRACT|PRICING|PRICE)\b",
            "",
            pricing_line[:mode_match.start()],
            flags=re.IGNORECASE
        ).strip(" -:")
        if not owner_text:
            owner_text = str(group_value).strip()
        owner_word = re.match(r"[A-Z0-9]+", owner_text, re.IGNORECASE)
        owner_key = (
            re.sub(r"[^A-Z0-9]", "", owner_word.group(0).upper())
            if owner_word
            else ""
        )
        if owner_key == "TBC":
            owner_key = "THEBUYERSCONSORTIUM"
    else:
        owner_word = re.match(r"[A-Z0-9]+", pricing_line, re.IGNORECASE)
        owner_key = (
            re.sub(r"[^A-Z0-9]", "", owner_word.group(0).upper())
            if owner_word
            else ""
        )
    return owner_key, mop

def normalize_contract_mop(value):
    mop_text = re.sub(r"[^A-Z]", "", str(value).upper())
    if mop_text == "D" or "DIRECT" in mop_text:
        return "D"
    if mop_text == "I" or "INDIRECT" in mop_text:
        return "I"
    return ""

def get_file_prefix_details(file_name):
    extracted_prefix = extract_prefix_from_filename(file_name)
    prefix_details = get_group_from_prefix(extracted_prefix)
    file_stem = os.path.splitext(os.path.basename(str(file_name)))[0]
    if file_stem.startswith("3"):
        direct_dm_prefix = "369991"
        prefix_label = "STARTINGWITH3369991"
    elif file_stem.startswith("6"):
        direct_dm_prefix = "619"
        prefix_label = "STARTINGWITH6619"
    else:
        return extracted_prefix, prefix_details

    normalized_prefixes = (
        prefix_df["Prefix"]
        .fillna("")
        .astype(str)
        .map(lambda value: re.sub(r"[^A-Z0-9]", "", value.upper()))
    )
    matching_rows = prefix_df.loc[normalized_prefixes == prefix_label]
    if matching_rows.empty:
        print(
            "Direct DM prefix rule not found in Prefix.xlsx: "
            f"{prefix_label}"
        )
        return extracted_prefix, prefix_details

    row = matching_rows.iloc[0]
    direct_dm_details = {
        "Group": str(row.get("Group", "")).strip(),
        "Pricing": str(row.get("Pricing", "")).strip(),
        "Type of Customer": str(
            row.get("Type of Customer", "")
        ).strip()
    }
    _, configured_mop = get_contract_owner_and_mop(
        direct_dm_details.get("Pricing", ""),
        direct_dm_details.get("Group", "")
    )
    customer_type = re.sub(
        r"[^A-Z]",
        "",
        str(direct_dm_details.get("Type of Customer", "")).upper()
    )
    if direct_dm_details and (
        configured_mop == "D"
        or (
            "DIRECT" in customer_type
            and "INDIRECT" not in customer_type
        )
    ):
        print(
            "Direct DM prefix override: "
            f"{extracted_prefix!r} -> {direct_dm_prefix!r}"
        )
        return direct_dm_prefix, direct_dm_details

    return extracted_prefix, prefix_details

def filter_contract_rows_for_pricing(
    contract_rows,
    pricing_value,
    group_value,
    invoice_date
):
    configured_owner_key, configured_mop = get_contract_owner_and_mop(
        pricing_value,
        group_value
    )
    if not configured_owner_key:
        return contract_rows.iloc[0:0].copy()

    is_cencora_indirect_pricing = any(
        re.sub(
            r"[^A-Z0-9]",
            "",
            re.sub(r"^\s*\d+\s*[.)]\s*", "", line).upper()
        ).startswith("CENCORAINDIRECT")
        for line in str(pricing_value).splitlines()
    )
    if is_cencora_indirect_pricing:
        configured_mop = "I"

    owner_names = contract_rows["Owner Name"].map(
        lambda value: re.sub(r"[^A-Z0-9]", "", str(value).upper())
    )
    normalized_pricing = re.sub(r"[^A-Z0-9]", "", str(pricing_value).upper())
    cardinal_owner_prefixes = tuple(
        owner_key
        for owner_key in ("CARDINALPRIMARY", "CARDINALBACKUP")
        if owner_key in normalized_pricing
    )
    if is_cencora_indirect_pricing:
        owner_match = owner_names.str.startswith(
            ("CENCORAPHARMAGEN", "PHARMACYSELECTCENCORA"),
            na=False
        )
    elif configured_owner_key == "CARDINAL" and cardinal_owner_prefixes:
        owner_match = owner_names.str.startswith(
            cardinal_owner_prefixes,
            na=False
        )
    else:
        owner_match = owner_names.str.startswith(
            configured_owner_key,
            na=False
        )
    selected_rows = contract_rows.loc[owner_match].copy()
    if configured_mop:
        if "MOP" not in selected_rows.columns:
            print(
                "Contract lookup is missing Product MOP; "
                f"cannot match configured {configured_mop} pricing"
            )
            return selected_rows.iloc[0:0].copy()
        normalized_mops = selected_rows["MOP"].map(normalize_contract_mop)
        if configured_mop == "D,I":
            selected_rows = selected_rows.loc[
                normalized_mops.isin({"D", "I"})
            ].copy()
        else:
            selected_rows = selected_rows.loc[
                normalized_mops.eq(configured_mop)
            ].copy()

    invoice_date_value = parse_date_value(invoice_date)
    if pd.isna(invoice_date_value):
        print("Invoice date is unavailable; no dated contract can be selected")
        return selected_rows.iloc[0:0].copy()

    start_dates = selected_rows["Start Date"].map(parse_date_value)
    end_dates = selected_rows["End Date"].map(parse_date_value)
    active_rows = (
        start_dates.notna()
        & end_dates.notna()
        & start_dates.le(invoice_date_value)
        & end_dates.gt(invoice_date_value)
    )
    selected_rows = selected_rows.loc[active_rows].copy()
    selected_rows["Start Date"] = start_dates.loc[active_rows]
    selected_rows["End Date"] = end_dates.loc[active_rows]
    selected_rows["NDC_MATCH"] = (
        selected_rows["Product Ref Id"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
        .str.strip()
    )
    selected_rows = selected_rows.loc[
        selected_rows["NDC_MATCH"].ne("")
    ].sort_values(
        by=["Price", "Start Date", "End Date"],
        ascending=[True, False, False]
    ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
    print(
        f"Contract selection for {configured_owner_key}/{configured_mop or 'any MOP'} "
        f"on {invoice_date_value:%m/%d/%Y}: {len(selected_rows)} priced NDC rows"
    )
    return selected_rows

def get_contract_pricing_comment(pricing_value, group_value):
    pricing_lines = [
        re.sub(r"^\s*\d+\s*[.)]\s*", "", line).strip()
        for line in str(pricing_value).splitlines()
        if line.strip() and line.strip().lower() not in {"nan", "none"}
    ]
    contract_pricing_line = next(
        (
            line for line in pricing_lines
            if not re.search(
                r"\b(?:IF\s+NOT\s+FOUND|THEN\s+STANDARD)\b",
                line,
                re.IGNORECASE
            )
        ),
        ""
    )
    if contract_pricing_line:
        return contract_pricing_line

    _, mop = get_contract_owner_and_mop(pricing_value, group_value)
    owner_name = str(group_value).strip() or "Contract"
    return f"{owner_name} - {mop}" if mop else owner_name
    
def extracted_invoice_date_from_pdf(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:



        
        for page_number, page in enumerate(pdf.pages, start=1):
            text = extract_page_text(page)

            print(f"\n--- PDF text: {os.path.basename(pdf_path)} | page {page_number} ---")
            if not text:
                print("No machine-readable text found on this page; OCR would be required to read its visual content.")
                continue
            print(text)

            normalized_text = re.sub(r"\s+", " ", text)
            date_patterns = [
                r"\b(?:Claim|CLM)\s*Date\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                r"\bInvoice\s*Date\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                r"\bDebit\s*Date\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                r"\bCreated\s*:\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                r"\bDate\s*[:\-]\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})"
            ]
            for pattern in date_patterns:
                match = re.search(pattern, normalized_text, re.IGNORECASE)
                if match:
                    parsed_date = parse_date_value(match.group(1))
                    if not pd.isna(parsed_date):
                        return parsed_date.strftime("%m/%d/%Y")

            if page_number > 3:
                continue
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            top_right_words = [
                word for word in words
                if word["x0"] >= page.width * 0.65
                and word["top"] <= page.height * 0.18
            ]
            top_right_text = " ".join(
                word["text"]
                for word in sorted(
                    top_right_words,
                    key=lambda word: (word["top"], word["x0"])
                )
            )
            written_date_match = re.search(
                r"\b("
                r"January|February|March|April|May|June|July|August|"
                r"September|October|November|December"
                r")\s+\d{1,2},?\s+\d{4}\b",
                top_right_text,
                re.IGNORECASE
            )
            if written_date_match:
                written_date = pd.to_datetime(
                    written_date_match.group(0),
                    errors="coerce"
                )
                if not pd.isna(written_date):
                    return written_date.strftime("%m/%d/%Y")
    return ""
# LOAD PREFIX FILE
prefix_df = pd.read_excel(PREFIX_FILE)
prefix_df.columns = prefix_df.columns.str.strip()
prefix_df["Prefix"] = prefix_df["Prefix"].astype(str).str.strip().str.upper()
prefix_df["Group"] = prefix_df["Group"].astype(str).str.strip().str.upper()
prefix_df["Pricing"] = prefix_df["Pricing"].astype(str).str.strip()
prefix_df["Type of Customer"] = prefix_df["Type of Customer"].astype(str).str.strip()
# LOAD LOOKUP FILE
lookup_workbook = pd.ExcelFile(LOOKUP_FILE)
lookup_sheet = (
    "Sheet1"
    if "Sheet1" in lookup_workbook.sheet_names
    else lookup_workbook.sheet_names[0]
)
lookup_raw = pd.read_excel(
    LOOKUP_FILE,
    sheet_name=lookup_sheet,
    header=None
)
lookup_header_row = next(
    (
        row_index
        for row_index, row in lookup_raw.iterrows()
        if any(
            "product" in re.sub(r"[^a-z0-9]", "", str(value).lower())
            and "ref" in re.sub(r"[^a-z0-9]", "", str(value).lower())
            for value in row
        )
    ),
    0
)
lookup_df = lookup_raw.iloc[lookup_header_row + 1:].copy()
lookup_df.columns = lookup_raw.iloc[lookup_header_row].tolist()
lookup_df.columns = lookup_df.columns.str.strip()
lookup_df.rename(columns={
    "Contract Owner Name": "Owner Name",
    "Product MOP": "MOP",
    "Contract Product Price": "Price"
}, inplace=True)
lookup_df.rename(
    columns={
        column: "Product Ref Id"
        for column in lookup_df.columns
        if "product" in re.sub(r"[^a-z0-9]", "", str(column).lower())
        and "ref" in re.sub(r"[^a-z0-9]", "", str(column).lower())
    },
    inplace=True
)
lookup_df["Product Ref Id"] = lookup_df["Product Ref Id"].astype(str).str.strip()
lookup_df["Price"] = pd.to_numeric(
    lookup_df["Price"].astype(str).str.replace("$", "", regex=False).str.strip(),
    errors="coerce"
)
lookup_df["Owner Name"] = lookup_df["Owner Name"].astype(str).str.strip().str.upper()
lookup_df["NDC_MATCH"] = (
    lookup_df["Product Ref Id"]
    .astype(str)
    .str.replace(r"\D", "", regex=True)
    .str.strip()
)
# DATE CLEANING
lookup_df["Start Date"] = lookup_df["Start Date"].map(parse_date_value)
lookup_df["End Date"] = lookup_df["End Date"].map(parse_date_value)
# PROCESS FILES
for file in pdf_files:
    if file.startswith("~$"):
        continue
    if file.lower().endswith(".pdf"):
        # PREFIX DETAILS
        prefix_value, prefix_details = get_file_prefix_details(file)
        # SAFE FALLBACKS
        group_value = str(
            prefix_details.get("Group", "")
        ).strip().upper()
        pricing_value = str(
            prefix_details.get("Pricing", "")
        ).strip().upper()
        customer_type = str(
            prefix_details.get("Type of Customer", "")
        ).strip().upper()
        print("Prefix :", prefix_value)
        print("Group :", group_value)
        print("Pricing :", pricing_value)
        print("Customer Type :", customer_type)  
        pdf_path = os.path.join(PDF_DIR, file)  
        # INVOICE DATE (FROM PDF)
        invoice_date_string = extracted_invoice_date_from_pdf(pdf_path)
        invoice_date = parse_date_value(invoice_date_string)
        # Convert to MM/DD/YYYY string (for your contract_pricing filter)
        invoice_date_formatted = invoice_date.strftime("%m/%d/%Y") if not pd.isna(invoice_date) else ""
        if invoice_date_formatted:
            print(f"Invoice date (Claim Date): {invoice_date_formatted}")
        else:
            print(f"Could not extract invoice/claim date from {file}")
        if re.sub(r"[^A-Z0-9]", "", pricing_value.upper()).startswith("WAC"):
            owner_names = lookup_df["Owner Name"].map(
                lambda value: re.sub(r"[^A-Z0-9]", "", str(value).upper())
            )
            wac_rows = lookup_df.loc[
                owner_names.str.contains("DEFAULTWACPRICE", na=False)
            ].copy()
            filtered_lookup_df = filter_contract_rows_for_pricing(
                wac_rows,
                "DEFAULT WAC PRICE",
                group_value,
                invoice_date
            )
        else:
            filtered_lookup_df = filter_contract_rows_for_pricing(
                lookup_df,
                pricing_value,
                group_value,
                invoice_date
            )
        print(f"Rows after filter: {len(filtered_lookup_df)}")
# STANDARD LOOKUP FILE (ROBUST FIX)
standard_workbook = pd.ExcelFile(STANDARD_FILE)
standard_raw = pd.read_excel(
    STANDARD_FILE,
    sheet_name=standard_workbook.sheet_names[0],
    header=None
)
standard_header_row = next(
    (
        row_index
        for row_index, row in standard_raw.iterrows()
        if any("ndc" in str(value).lower() for value in row)
    ),
    0
)
standard_df = standard_raw.iloc[standard_header_row + 1:].copy()
standard_df.columns = standard_raw.iloc[standard_header_row].tolist()
standard_df.columns = standard_df.columns.str.strip()               # Normalize column names (VERY IMPORTANT)
ndc_columns = [col for col in standard_df.columns if "ndc" in str(col).lower()]
price_columns = [
    col for col in standard_df.columns
    if any(term in str(col).lower() for term in ["price", "pricing", "cost", "wac", "amount", "value"])
    and col not in ndc_columns
]
ndc_col = ndc_columns[0] if ndc_columns else standard_df.columns[0]
price_col = price_columns[0] if price_columns else standard_df.columns[1]
standard_df.rename(columns={                # Rename to standard names
    ndc_col: "NDC",
    price_col: "Standard Price"
}, inplace=True)
standard_df["NDC"] = standard_df["NDC"].astype(str).str.strip()     # Clean data
standard_df["Standard Price"] = (
    standard_df["Standard Price"]
    .astype(str)
    .str.replace("$", "", regex=False)
    .str.strip()
)
# SALES LOAD LOOKUP FILE (FIXED)
sales_df = pd.read_excel(SALES_FILE, sheet_name=0)
sales_df_batch_lookup = sales_df.copy()
sales_df_batch_lookup.columns = sales_df_batch_lookup.columns.str.strip()
try:
    book2_df = pd.read_excel(BOOK2_FILE, sheet_name=0)
    book2_df.columns = book2_df.columns.str.strip()
except (OSError, ValueError) as e:
    book2_df = pd.DataFrame()
    print("Book2 unavailable for invalid-lot validation:", e)
sales_df.columns = sales_df.columns.str.strip()             # Clean columns
sales_df.rename(columns={           # Rename correctly based on your sheet
    "NDC and Lot": "key",
    "Exp": "SAP Expiry Date"
}, inplace=True)
sales_df["key"] = sales_df["key"].astype(str).str.strip()       # Clean key
sales_df_gsv = sales_df.copy()
# MCKESSON SALES LOAD LOOKUP FILE (FIXED)
mck_df = pd.read_excel(MCKESSON_FILE, sheet_name=0)
mck_df.columns = mck_df.columns.str.strip()
mck_df.rename(columns={                 # Rename columns (adjust if needed)
    "NDC and Lot": "key"
}, inplace=True)
mck_df["key"] = mck_df["key"].astype(str).str.strip()
# Cencora SALES LOAD LOOKUP FILE (FIXED - ROBUST)
cencora_df = pd.read_excel(CENCORA_FILE, sheet_name=0)
cencora_df.columns = cencora_df.columns.str.strip()                 # Clean column names
key_col = None                                             # Auto-detect key column (VERY IMPORTANT) 
for col in cencora_df.columns:
    if "ndc" in col.lower() and "lot" in col.lower():
        key_col = col
        break
if not key_col:
    raise Exception("SAP NDC+LOT column found in Cencora file")
cencora_df.rename(columns={key_col: "key"}, inplace=True)                   # Rename dynamically
cencora_df["key"] = cencora_df["key"].astype(str).str.strip()                           # Clean key
# Cardinal SALES LOAD LOOKUP FILE (FIXED - ROBUST)
cardinal_df = pd.read_excel(CARDINAL_FILE, sheet_name=0)
cardinal_df.columns = cardinal_df.columns.str.strip()
key_col = None                                                      # Auto-detect key column (robust like Cencora)
for col in cardinal_df.columns: 
    if "ndc" in col.lower() and "lot" in col.lower():
        key_col = col
        break
if not key_col:
    raise Exception("NDC+LOT column not found in CARDINAL file")
cardinal_df.rename(columns={key_col: "key"}, inplace=True)
cardinal_df["key"] = cardinal_df["key"].astype(str).str.strip()
# CUSTOMER CONFIGURATION
CUSTOMER_CONFIG = {
    "CENCORA": {
        "keywords": [
            "cencora",
            "amerisourcebergen",
            "amerisource",
            "walgreens",
            "walgreen",
            "cgp"
        ],
        "sales_df": cencora_df,
        "sales_column": "Cencora Sales Verification",
        "owner_suffix": "CENCORA",
        "mop": "I"
    },
    "MCKESSON": {
        "keywords": [
            "mckesson",
            "@mckesson",
            "psas"
        ],
        "sales_df": mck_df,
        "sales_column": "Mckesson Sales Verification",
        "owner_suffix": "MCKESSON",
        "mop": "I"
    },
    "CARDINAL": {
        "keywords": [
            "cardinal",
            "cvs",
            "albertsons"
        ],
        "sales_df": cardinal_df,
        "sales_column": "Cardinal Sales Verification",
        "owner_suffix": "CARDINAL",
        "mop": "I"
    },

    "GENERAL": {
        "keywords": [],
        "sales_df": sales_df,
        "sales_column": "General Sales Verification",
        "owner_suffix": "",
        "mop": "D"
    }
}
# DETECT CUSTOMER
def detect_customer(remit_to="", full_text=""):
    combined_text = f"{remit_to} {full_text}".lower()
    for customer_name, config in CUSTOMER_CONFIG.items():
        for keyword in config["keywords"]:
            if keyword.lower() in combined_text:
                return customer_name
    return "GENERAL"

# OTB SALES LOAD LOOKUP FILE (FIXED)
otb_df = pd.read_excel(OTB_FILE, sheet_name=0)
otb_df.columns = otb_df.columns.str.strip()
otb_key_column = next(
    (
        column for column in otb_df.columns
        if "NDC" in re.sub(r"[^A-Z0-9]", "", str(column).upper())
        and "LOT" in re.sub(r"[^A-Z0-9]", "", str(column).upper())
    ),
    None
)
otb_qty_column = next(
    (
        column for column in otb_df.columns
        if re.sub(r"[^A-Z0-9]", "", str(column).upper()) in {"QTY", "QUANTITY"}
    ),
    None
)
otb_sold_to_column = next(
    (
        column for column in otb_df.columns
        if re.sub(r"[^A-Z0-9]", "", str(column).upper())
        == "SOLDTOPARTYDESC"
    ),
    None
)
if otb_key_column is None:
    raise ValueError(
        "OTB workbook is missing an NDC+LOT column. "
        f"Available columns: {list(otb_df.columns)}"
    )
if otb_qty_column is None:
    raise ValueError(
        "OTB workbook is missing a Qty/Quantity column. "
        f"Available columns: {list(otb_df.columns)}"
    )
otb_df.rename(
    columns={otb_key_column: "key", otb_qty_column: "Qty"},
    inplace=True
)
otb_df["key"] = otb_df["key"].astype(str).str.strip()
# # COLD STORAGE LOAD LOOKUP FILE (UPDATED)
# cold_df = pd.read_excel(COLD_STORAGE_FILE, sheet_name=0)
# cold_df.columns = cold_df.columns.str.strip()
# cold_df.rename(columns={                                            # Rename NDC column
#     "NDC Code": "NDC_MATCH"
# }, inplace=True)
def normalize_ndc(value):
    ndc = str(value).strip()
    if ndc.lower() in {"", "nan", "none"}:
        return ""
    ndc = re.sub(r"\.0$", "", ndc)
    return re.sub(r"\D", "", ndc)

def lookup_ndc_price(value, price_map):
    ndc = normalize_ndc(value)
    if not ndc:
        return None
    if ndc in price_map:
        return price_map[ndc]

    possible_keys = set()
    if len(ndc) == 11:
        for zero_position in (4, 5, 8):
            if ndc[zero_position] == "0":
                possible_keys.add(
                    ndc[:zero_position] + ndc[zero_position + 1:]
                )
    elif len(ndc) == 10:
        possible_keys.update(
            ndc[:zero_position] + "0" + ndc[zero_position:]
            for zero_position in (4, 5, 8)
        )
    matching_prices = {
        price_map[key]
        for key in possible_keys
        if key in price_map
    }
    if len(matching_prices) == 1:
        return matching_prices.pop()
    return None

def lookup_standard_price(value, price_map):
    return lookup_ndc_price(value, price_map)

def normalize_lookup_header(value):
    text = str(value).strip()
    if text.lower() in {"", "nan", "none"}:
        return ""
    text = re.sub(r"\.0$", "", text)
    return re.sub(r"[^A-Z0-9]", "", text.upper())

def normalize_lookup_text(value):
    text = str(value).strip()
    if text.lower() in {"", "nan", "none"}:
        return ""
    return re.sub(r"\s+", " ", text).casefold()

def normalize_product_words(value):
    generic_words = {
        "each", "tablet", "tablets", "capsule", "capsules", "caplet",
        "caplets", "injection", "solution", "suspension", "oral", "for",
        "with", "and", "the", "mg", "mcg", "ml", "unit", "units"
    }
    return {
        word for word in re.findall(r"[a-z]+", normalize_lookup_text(value))
        if len(word) >= 4 and word not in generic_words
    }

# cold_df["NDC_MATCH"] = cold_df["NDC_MATCH"].apply(normalize_ndc)
# cold_df = cold_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")                           # OPTIONAL: remove duplicates (keep first match)
# DOSAGE LOOKUP (MULTI-COLUMN MAPPING)
dosage_df = pd.read_excel(DOSAGE_FILE)
dosage_df.columns = dosage_df.columns.str.strip()                       # Clean columns
dosage_df.rename(columns={"NDC Code": "NDC_MATCH"}, inplace=True)                   # Rename key column
dosage_df["NDC_MATCH"] = (
    dosage_df["NDC_MATCH"].map(normalize_ndc)
)
dosage_df = dosage_df.drop_duplicates(subset=["NDC_MATCH"], keep="first")                       # Remove duplicates
required_cols = [                                                       # Select required columns (range from NDC Code → Dimensions)
    "NDC_MATCH",
    "Material Description",
    "Sub Brand",
    "Size/dimenssions",
    "Dimensions"
]
required_cols = [col for col in required_cols if col in dosage_df.columns]                                      # Keep only existing columns (safe)
dosage_df = dosage_df[required_cols]
# COMMON HELPERS
def extract_lines(pdf_path):
    lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            if text:
                lines.extend([l.strip() for l in text.split("\n") if l.strip()])
    return lines
def detect_vendor(text):
    t = text.lower()
    normalized_text = re.sub(r"[^a-z0-9]+", " ", t)
    if (
        "purchase order" in normalized_text
        and "capital wholesale" in normalized_text
        and (
            "return date" in normalized_text
            or "qty returned" in normalized_text
        )
    ):
        return "CARDINAL_RETURN"
    if "debit memo" in normalized_text and all(
        label in normalized_text
        for label in (
            "item",
            "ndc",
            "lot number",
            "unit cost",
            "ext cost"
        )
    ):
        return "SOUTHPOINTE"
    if (
        (
            "manufacturer packing slip" in normalized_text
            or "manufacturer packaging slip" in normalized_text
        )
        and any(
            name in normalized_text
            for name in (
                "ark rx returns solution",
                "ark returns solution",
                "ark business services"
            )
        )
    ):
        return "ARK_RETURN"
    if "return authorization request form" in normalized_text:
        return "QUALANEX_RETURN_FORM"
    if (
        (
            "manufacturer packing slip" in normalized_text
            or "manufacturer packaging slip" in normalized_text
        )
        and "issue credit to" in normalized_text
        and "wholesaler" in normalized_text
    ):
        return "PACKINGSLIP"
    if "henry schein" in normalized_text and (
        "debit memorandum" in normalized_text
        or "debit memo" in normalized_text
    ):
        return "HENRYSCHEIN"
    if "npr inc" in normalized_text and "debit memo" in normalized_text:
        return "NPR"
    if "return goods packing list" in normalized_text:
        return "RETURNGOODS"
    if all(
        heading in normalized_text
        for heading in (
            "returned by customer",
            "issue credit to wholesaler",
            "lot number",
            "expiration",
            "unit cost",
            "total"
        )
    ):
        return "RETURNFORM"
    if all(
        label in normalized_text
        for label in ("units in pkg", "full qty", "partial qty", "lot")
    ):
        return "PACKINGSLIP"
    if (
        "return goods invoice" in normalized_text
        and all(
            label in normalized_text
            for label in (
                "ndc",
                "description",
                "lot",
                "full",
                "partial"
            )
        )
    ):
        return "PACKINGSLIP"
    if (
        "packing slip" in normalized_text
        and all(
            label in normalized_text
            for label in (
                "product name",
                "ndc",
                "exp date",
                "lot number"
            )
        )
    ):
        return "PACKINGSLIP"
    if re.search(
        r"\b(?:GA|VA)\s*-\s*\d{10,11}\b"
        r".{0,500}?\$\s*[\d,]+\.\d{2}\s+\$\s*[\d,]+\.\d{2}",
        text,
        re.I | re.S
    ):
        return "PHARMALINK"
    if "inmar" in t:
        return "INMAR"
    if "pharma logistics" in t or "pharmalogistics" in t:
        return "PHARMALOGISTICS"
    if re.search(
        r"\d{10,11}.*\$[\d,]+\.\d+\s+\$[\d,]+\.\d+",
        text,
        re.S
    ):
        return "PHARMALINK"
    return "UNKNOWN"

def parse_flattened_debit_memo(lines):
    normalized_header = re.sub(
        r"[^A-Z0-9]",
        "",
        " ".join(lines).upper()
    )
    is_qualanex_form = "RETURNAUTHORIZATIONREQUESTFORM" in normalized_header
    has_item_headers = all(
        label in normalized_header
        for label in (
            "NDC",
            "DESCRIPTION",
            "QUANTITY",
            "LOTNO",
            "EXPIRATION",
            "RETPRICE"
        )
    )
    if not (is_qualanex_form or has_item_headers):
        return []

    item_start = re.compile(r"^\s*(\d{5})\s*-\s*")
    item_blocks = []
    current_block = []
    for line in lines:
        if item_start.match(line):
            if current_block:
                item_blocks.append(" ".join(current_block))
            current_block = [line]
        elif re.match(r"^\s*(?:total\b|page\s+\d+\b)", line, re.IGNORECASE):
            continue
        elif current_block and line.strip():
            current_block.append(line.strip())
    if current_block:
        item_blocks.append(" ".join(current_block))

    rows = []
    date_pattern = re.compile(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b")
    price_pattern = re.compile(r"\$?\s*([\d,]+\.\d{2})")
    lot_before_date_pattern = re.compile(
        r"\b(?=[A-Z0-9-]*[A-Z])(?=[A-Z0-9-]*\d)"
        r"[A-Z0-9][A-Z0-9-]{4,}\s+"
        r"\d{1,2}/\d{1,2}/\d{2,4}\b",
        re.IGNORECASE
    )
    item_prefix_pattern = re.compile(r"^\s*(\d{5})\s*-\s*")
    ndc_suffix_pattern = re.compile(
        r"(?<!\d)(\d{4})\s*-\s*(\d{2})(?!\d)"
    )
    disposition_pattern = re.compile(
        r"\b([FPE])\s+(\d+(?:\.\d+)?)\s+"
        r"\$?([\d,]+\.\d{2})\s+\$?([\d,]+\.\d{2})\b",
        re.IGNORECASE
    )
    form_instruction_pattern = re.compile(
        r"\b(?:EMAIL\s+THE\s+COMPLETED\s+FORM|"
        r"RETURN\s+AUTHORIZATION\s+REQUEST\s+FORM|"
        r"EMAIL\s*[-:])\b",
        re.IGNORECASE
    )

    for block in item_blocks:
        item_prefix_match = item_prefix_pattern.search(block)
        if not item_prefix_match:
            continue
        ndc_suffix_match = ndc_suffix_pattern.search(
            block,
            item_prefix_match.end()
        )
        if not ndc_suffix_match:
            print(
                "[PDF WARNING] Could not complete NDC for flattened "
                f"debit-memo item beginning with {item_prefix_match.group(1)}"
            )
            continue
        ndc = item_prefix_match.group(1) + "".join(
            ndc_suffix_match.groups()
        )
        date_match = date_pattern.search(block)
        price_matches = list(price_pattern.finditer(block))
        lot_match = lot_before_date_pattern.search(block)
        lot = lot_match.group(0).split()[0] if lot_match else ""
        quantity = ""
        unit_price = ""
        extended_cost = ""
        disposition_match = disposition_pattern.search(block)
        if disposition_match:
            quantity = disposition_match.group(2)
            unit_price = disposition_match.group(3).replace(",", "")
            extended_cost = disposition_match.group(4).replace(",", "")
            disposition = disposition_match.group(1).upper()
        else:
            disposition = "F"

        if not quantity and date_match:
            post_date_text = block[date_match.end():]
            quantity_match = re.match(
                r"\s*[FPE]\s+(\d+(?:\.\d+)?)\b",
                post_date_text,
                re.IGNORECASE
            )
            if quantity_match:
                quantity = quantity_match.group(1)

        quantity_match = None
        if lot_match:
            before_lot = block[:lot_match.start()].rstrip()
            quantity_match = re.search(
                r"(?<![\w.])(\d+(?:\.\d+)?)\s*$",
                before_lot
            )
            if not quantity and quantity_match:
                quantity = quantity_match.group(1)

        description = block[item_prefix_match.end():]
        description = (
            description[:ndc_suffix_match.start() - item_prefix_match.end()]
            + description[ndc_suffix_match.end() - item_prefix_match.end():]
        )
        if lot_match:
            description = re.sub(
                rf"\b{re.escape(lot)}\b",
                "",
                description,
                count=1,
                flags=re.IGNORECASE
            )
        if quantity_match:
            quantity_start = quantity_match.start(1) - item_prefix_match.end()
            quantity_end = quantity_match.end(1) - item_prefix_match.end()
            description = (
                description[:quantity_start] + description[quantity_end:]
            )
        if date_match:
            description = description.replace(date_match.group(0), "", 1)
        form_instruction = form_instruction_pattern.search(description)
        if form_instruction:
            description = description[:form_instruction.start()]
            description = re.sub(
                r"\b(?:PLEASE|ASE)\s*$",
                "",
                description,
                flags=re.I
            )
        description = price_pattern.sub("", description)
        description = re.sub(
            r"\b(?:SHORT\s+DATED|SHORT|DATED|EXPIRED|OVERSTOCK|"
            r"RET(?:URN)?\s+PRICE|EXPIRATION|REASON|QUANTITY|"
            r"LOT\s+NO\.?|NDC|DESCRIPTION|F|P|E)\b",
            "",
            description,
            flags=re.IGNORECASE
        )
        description = re.sub(r"\s+", " ", description).strip(" :-")

        if not unit_price and price_matches:
            if len(price_matches) >= 2:
                unit_price = price_matches[-2].group(1).replace(",", "")
                extended_cost = price_matches[-1].group(1).replace(",", "")
            else:
                unit_price = price_matches[-1].group(1).replace(",", "")
        if not extended_cost:
            extended_cost = multiply_money(unit_price, quantity)

        expiry_date = ""
        if date_match:
            parsed_expiry = parse_date_value(date_match.group(0))
            if not pd.isna(parsed_expiry):
                expiry_date = parsed_expiry.strftime("%m/%d/%Y")

        rows.append({
            "NDC/UPC": ndc,
            "NDC PREFIX": "",
            "DESCRIPTION": description,
            "LOT#": lot,
            "EXP.DATE": expiry_date,
            "F/P/E": disposition,
            "QTY": quantity,
            "PARTIAL": "",
            "UNIT COST": unit_price,
            "EXTENDED COST": extended_cost,
            "Quantity": "",
            "Concatenate": ""
        })

    print(f"[PDF DEBUG] Flattened debit-memo rows returned: {len(rows)}")
    return rows

def parse_south_pointe_debit_memo(pdf_path):
    rows = []
    text_row_pattern = re.compile(
        r"^\s*\d{5,7}\s+"
        r"(?P<description>.+?)\s+"
        r"(?P<ndc>\d{10,11})\s+"
        r"(?P<lot>[A-Z0-9-]+)\s+"
        r"(?P<expiry>\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\s+"
        r"(?P<quantity>\d+(?:\.\d+)?)\s+"
        r"\$?(?P<unit_cost>[\d,]+\.\d{2})\s+"
        r"\$?(?P<extended_cost>[\d,]+(?:\.\d{2}|\s\d{2}))\s*$",
        re.IGNORECASE
    )

    def normalize_money_text(value):
        value = value.replace(",", "").strip()
        if re.fullmatch(r"\d+\s\d{2}", value):
            return re.sub(r"\s+", ".", value)
        return value

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            page_text = extract_page_text(page)
            if not page_text:
                continue
            page_rows = []
            for line in page_text.splitlines():
                match = text_row_pattern.match(line.strip())
                if not match:
                    continue
                values = match.groupdict()
                parsed_expiry = parse_date_value(values["expiry"])
                page_rows.append({
                    "NDC/UPC": values["ndc"],
                    "NDC PREFIX": "",
                    "DESCRIPTION": values["description"].strip(" :-"),
                    "SIZE/DSG": "",
                    "LOT#": values["lot"],
                    "EXP.DATE": (
                        parsed_expiry.strftime("%m/%d/%Y")
                        if not pd.isna(parsed_expiry)
                        else ""
                    ),
                    "F/P/E": "F",
                    "QTY": values["quantity"],
                    "PARTIAL": "",
                    "UNIT COST": normalize_money_text(values["unit_cost"]),
                    "EXTENDED COST": normalize_money_text(
                        values["extended_cost"]
                    ),
                    "Quantity": "",
                    "Concatenate": ""
                })
            if page_rows:
                rows.extend(page_rows)
                continue

    header_aliases = {
        "item": {"ITEM", "ITEMNO", "ITEMNUMBER"},
        "description": {"DESCRIPTION"},
        "ndc": {"NDC", "NDCNUMBER"},
        "lot": {"LOT", "LOTNUMBER"},
        "expiry": {"EXPDATE", "EXPIRYDATE", "EXPIRATIONDATE"},
        "quantity": {"QTY", "QUANTITY"},
        "unit_cost": {"UNITCOST"},
        "extended_cost": {"EXTCOST", "EXTENDEDCOST"}
    }

    def normalized(value):
        return re.sub(r"[^A-Z0-9]", "", value.upper())

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            if not words:
                extract_page_text(page)
                words = page.extract_words(x_tolerance=2, y_tolerance=3)
            if not words:
                print(
                    "[PDF WARNING] South Pointe page "
                    f"{page_number} has no positioned text to parse."
                )
                continue

            lines = []
            for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
                matching_line = next(
                    (
                        line for line in lines
                        if abs(line[0]["top"] - word["top"]) <= 3
                    ),
                    None
                )
                if matching_line is None:
                    lines.append([word])
                else:
                    matching_line.append(word)

            headers = {}
            header_top = None
            for line in lines:
                ordered = sorted(line, key=lambda item: item["x0"])
                found = {}
                for field, aliases in header_aliases.items():
                    for start in range(len(ordered)):
                        combined = ""
                        previous = None
                        for end in range(start, len(ordered)):
                            current = ordered[end]
                            if (
                                previous is not None
                                and current["x0"] - previous["x1"] > 30
                            ):
                                break
                            combined += normalized(current["text"])
                            if combined in aliases:
                                found[field] = (
                                    ordered[start]["x0"] + current["x1"]
                                ) / 2
                                break
                            if not any(alias.startswith(combined) for alias in aliases):
                                break
                            previous = current
                        if field in found:
                            break
                if {"item", "description", "ndc", "lot", "expiry",
                    "quantity", "unit_cost", "extended_cost"}.issubset(found):
                    headers = found
                    header_top = min(word["top"] for word in ordered)
                    break

            if not headers:
                print(
                    "[PDF WARNING] South Pointe table headers not found "
                    f"on page {page_number}."
                )
                continue

            ordered_headers = sorted(
                (center, field) for field, center in headers.items()
            )
            bounds = {}
            for index, (center, field) in enumerate(ordered_headers):
                left = (
                    0
                    if index == 0
                    else (ordered_headers[index - 1][0] + center) / 2
                )
                right = (
                    page.width
                    if index + 1 == len(ordered_headers)
                    else (center + ordered_headers[index + 1][0]) / 2
                )
                bounds[field] = (left, right)

            total_top = page.height
            for line in lines:
                line_text = normalized(
                    " ".join(word["text"] for word in line)
                )
                line_top = min(word["top"] for word in line)
                if line_top > header_top and "TOTALAMOUNT" in line_text:
                    total_top = min(total_top, line_top)

            item_left, item_right = bounds["item"]
            anchors = sorted(
                (
                    word for word in words
                    if word["top"] > header_top
                    and word["top"] < total_top
                    and item_left <= (word["x0"] + word["x1"]) / 2 < item_right
                    and re.fullmatch(r"\d{5,7}", word["text"].strip())
                ),
                key=lambda item: item["top"]
            )
            unique_anchors = []
            for anchor in anchors:
                if (
                    not unique_anchors
                    or anchor["top"] - unique_anchors[-1]["top"] > 3
                ):
                    unique_anchors.append(anchor)

            for index, anchor in enumerate(unique_anchors):
                row_top = max(header_top, anchor["top"] - 3)
                row_bottom = (
                    unique_anchors[index + 1]["top"] - 3
                    if index + 1 < len(unique_anchors)
                    else total_top
                )

                def column_words(field):
                    left, right = bounds[field]
                    return sorted(
                        (
                            word for word in words
                            if row_top <= word["top"] < row_bottom
                            and left <= (word["x0"] + word["x1"]) / 2 < right
                        ),
                        key=lambda item: (item["top"], item["x0"])
                    )

                def column_text(field):
                    return " ".join(
                        word["text"] for word in column_words(field)
                    ).strip()

                ndc = re.sub(r"\D", "", column_text("ndc"))
                lot = column_text("lot")
                expiry_text = column_text("expiry")
                expiry_match = re.search(
                    r"\d{1,2}[/-]\d{1,2}[/-]\d{2,4}",
                    expiry_text
                )
                quantity_match = re.search(
                    r"\d+(?:\.\d+)?",
                    column_text("quantity")
                )
                unit_cost_match = re.search(
                    r"[\d,]+(?:\.\d{2})",
                    column_text("unit_cost")
                )
                extended_cost_match = re.search(
                    r"[\d,]+(?:\.\d{2})",
                    column_text("extended_cost")
                )
                description = column_text("description")
                if len(ndc) not in {10, 11} or not description:
                    print(
                        "[PDF WARNING] South Pointe item "
                        f"{anchor['text']} on page {page_number} did not "
                        "have a usable NDC and description."
                    )
                    continue

                expiry_date = ""
                if expiry_match:
                    parsed_expiry = parse_date_value(expiry_match.group(0))
                    if not pd.isna(parsed_expiry):
                        expiry_date = parsed_expiry.strftime("%m/%d/%Y")

                quantity = (
                    quantity_match.group(0) if quantity_match else ""
                )
                unit_cost = (
                    unit_cost_match.group(0).replace(",", "")
                    if unit_cost_match else ""
                )
                extended_cost = (
                    extended_cost_match.group(0).replace(",", "")
                    if extended_cost_match else ""
                )
                if not extended_cost and unit_cost and quantity:
                    extended_cost = multiply_money(unit_cost, quantity)

                rows.append({
                    "NDC/UPC": ndc,
                    "NDC PREFIX": "",
                    "DESCRIPTION": description,
                    "SIZE/DSG": "",
                    "LOT#": lot,
                    "EXP.DATE": expiry_date,
                    "F/P/E": "F",
                    "QTY": quantity,
                    "PARTIAL": "",
                    "UNIT COST": unit_cost,
                    "EXTENDED COST": extended_cost,
                    "Quantity": "",
                    "Concatenate": ""
                })

    print(f"[PDF DEBUG] South Pointe debit memo rows returned: {len(rows)}")
    return rows

def parse_cardinal_purchase_order_return(pdf_path):
    ndc_pattern = re.compile(
        r"(?<!\d)(\d{5})\s*-?\s*(\d{3,4})\s*-?\s*(\d{2})(?!\d)"
    )
    lot_pattern = re.compile(
        r"\bLOT\s*#?\s*:?\s*([A-Z0-9][A-Z0-9-]*)",
        re.IGNORECASE
    )
    money_pattern = re.compile(r"^\$?[\d,]+\.\d{2}$")
    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(
                x_tolerance=2,
                y_tolerance=3,
                keep_blank_chars=False
            )
            if not words:
                continue

            lines = []
            for word in sorted(
                words,
                key=lambda item: (item["top"], item["x0"])
            ):
                line = next(
                    (
                        candidate for candidate in lines
                        if abs(candidate[0]["top"] - word["top"]) <= 3
                    ),
                    None
                )
                if line is None:
                    lines.append([word])
                else:
                    line.append(word)

            table_top = page.height * 0.1
            header_line = None
            for line in lines:
                ordered_line = sorted(line, key=lambda item: item["x0"])
                normalized_line = re.sub(
                    r"[^A-Z0-9]",
                    "",
                    " ".join(word["text"] for word in ordered_line).upper()
                )
                if all(
                    label in normalized_line
                    for label in (
                        "QTYRETURNED",
                        "ITEMNO",
                        "DESCRIPTION",
                        "UNITPRICE",
                        "AMOUNT"
                    )
                ):
                    header_line = ordered_line
                    table_top = max(word["bottom"] for word in header_line) + 3
                    break

            table_bottom = page.height
            for line in lines:
                ordered_line = sorted(line, key=lambda item: item["x0"])
                normalized_line = re.sub(
                    r"[^A-Z0-9]",
                    "",
                    " ".join(word["text"] for word in ordered_line).upper()
                )
                line_top = min(word["top"] for word in ordered_line)
                if line_top >= table_top and "POTOTAL" in normalized_line:
                    table_bottom = line_top
                    break

            column_ratios = {
                "quantity": (0.02, 0.15),
                "item": (0.15, 0.335),
                "description": (0.335, 0.66),
                "unit_price": (0.66, 0.80),
                "amount": (0.82, 0.98)
            }
            if header_line:
                header_centers = {}
                for field, pattern in (
                    ("quantity", r"QTY"),
                    ("item", r"ITEM"),
                    ("description", r"DESCRIPTION"),
                    ("unit_price", r"UNIT"),
                    ("amount", r"AMOUNT")
                ):
                    header_word = next(
                        (
                            word for word in header_line
                            if re.fullmatch(
                                pattern,
                                re.sub(r"[^A-Z]", "", word["text"].upper())
                            )
                        ),
                        None
                    )
                    if header_word:
                        header_centers[field] = (
                            header_word["x0"] + header_word["x1"]
                        ) / 2
                if len(header_centers) == len(column_ratios):
                    ordered_centers = sorted(
                        (center, field)
                        for field, center in header_centers.items()
                    )
                    column_bounds = {}
                    for index, (center, field) in enumerate(ordered_centers):
                        left = (
                            0
                            if index == 0
                            else (
                                ordered_centers[index - 1][0] + center
                            ) / 2
                        )
                        right = (
                            page.width
                            if index + 1 == len(ordered_centers)
                            else (
                                center + ordered_centers[index + 1][0]
                            ) / 2
                        )
                        column_bounds[field] = (left, right)
                else:
                    column_bounds = {
                        name: (
                            page.width * left,
                            page.width * right
                        )
                        for name, (left, right) in column_ratios.items()
                    }
            else:
                column_bounds = {
                    name: (
                        page.width * left,
                        page.width * right
                    )
                    for name, (left, right) in column_ratios.items()
                }

            item_left, item_right = column_bounds["item"]
            item_anchors = sorted(
                (
                    word for word in words
                    if table_top <= word["top"] < table_bottom
                    and min(item_left, page.width * 0.12) <= (
                        word["x0"] + word["x1"]
                    ) / 2 < max(item_right, page.width * 0.38)
                    and re.fullmatch(r"\d{5,7}", word["text"].strip())
                ),
                key=lambda word: word["top"]
            )
            unique_anchors = []
            for anchor in item_anchors:
                if (
                    not unique_anchors
                    or anchor["top"] - unique_anchors[-1]["top"] > 3
                ):
                    unique_anchors.append(anchor)

            for anchor_index, anchor in enumerate(unique_anchors):
                anchor_y = (anchor["top"] + anchor["bottom"]) / 2
                block_top = max(table_top, anchor["top"] - 3)
                block_bottom = (
                    unique_anchors[anchor_index + 1]["top"] - 3
                    if anchor_index + 1 < len(unique_anchors)
                    else table_bottom
                )
                block_bottom = min(block_bottom, table_bottom)

                def block_words(column):
                    left, right = column_bounds[column]
                    return [
                        word for word in words
                        if (
                            block_top <= word["top"] < block_bottom
                            and left <= (
                                word["x0"] + word["x1"]
                            ) / 2 < right
                        )
                    ]

                description_words = sorted(
                    block_words("description"),
                    key=lambda word: (word["top"], word["x0"])
                )
                item_detail_words = sorted(
                    block_words("item"),
                    key=lambda word: (word["top"], word["x0"])
                )
                description_text = " ".join(
                    word["text"] for word in description_words
                )
                item_detail_text = " ".join(
                    word["text"] for word in item_detail_words
                )
                ndc_match = (
                    ndc_pattern.search(description_text)
                    or ndc_pattern.search(item_detail_text)
                )
                row_block_text = " ".join(
                    word["text"]
                    for word in sorted(
                        (
                            word for word in words
                            if block_top <= word["top"] < block_bottom
                        ),
                        key=lambda word: (word["top"], word["x0"])
                    )
                )
                if ndc_match is None:
                    ndc_match = ndc_pattern.search(row_block_text)
                if ndc_match is None:
                    continue

                ndc_source = (
                    description_text
                    if ndc_pattern.search(description_text)
                    else (
                        item_detail_text
                        if ndc_pattern.search(item_detail_text)
                        else row_block_text
                    )
                )
                ndc_source_match = ndc_pattern.search(ndc_source)
                lot_source_suffix = ndc_source[
                    ndc_source_match.end():
                ]
                lot_match = lot_pattern.search(lot_source_suffix)
                if lot_match is None:
                    lot_match = lot_pattern.search(item_detail_text)
                if lot_match is not None:
                    lot = lot_match.group(1)
                else:
                    trailing_lot = re.search(
                        r"(?<![A-Z0-9])"
                        r"(?=[A-Z0-9-]{5,}\b)"
                        r"(?=[A-Z0-9-]*[A-Z])"
                        r"(?=[A-Z0-9-]*\d)"
                        r"[A-Z0-9][A-Z0-9-]{4,}",
                        lot_source_suffix,
                        re.IGNORECASE
                    )
                    lot = trailing_lot.group(0) if trailing_lot else ""

                ndc = "".join(ndc_match.groups())
                description = ndc_pattern.sub(
                    "",
                    description_text,
                    count=1
                )
                description = lot_pattern.sub("", description, count=1)
                if lot:
                    description = re.sub(
                        rf"\b{re.escape(lot)}\b",
                        "",
                        description,
                        count=1,
                        flags=re.IGNORECASE
                    )
                description = re.sub(
                    r"\b(?:VENDOR\s+ITEM|ITEM)\s*#?\s*:?",
                    "",
                    description,
                    flags=re.IGNORECASE
                )
                description = re.sub(r"\s+", " ", description).strip(" :-")

                def closest_column_value(column, pattern):
                    candidates = [
                        word for word in block_words(column)
                        if pattern.fullmatch(
                            word["text"].replace(",", "")
                        )
                    ]
                    if not candidates:
                        left, right = column_bounds[column]
                        candidates = [
                            word for word in words
                            if (
                                block_top <= word["top"] < block_bottom
                                and left - 8 <= (
                                    word["x0"] + word["x1"]
                                ) / 2 <= right + 8
                                and pattern.fullmatch(
                                    word["text"].replace(",", "")
                                )
                            )
                        ]
                    if not candidates:
                        return ""
                    return min(
                        candidates,
                        key=lambda word: abs(
                            (word["top"] + word["bottom"]) / 2 - anchor_y
                        )
                    )["text"].replace("$", "").replace(",", "")

                quantity = closest_column_value(
                    "quantity",
                    re.compile(r"\d+(?:\.\d+)?")
                )
                unit_price = closest_column_value(
                    "unit_price",
                    money_pattern
                )
                amount = closest_column_value("amount", money_pattern)
                missing_fields = [
                    field
                    for field, value in (
                        ("description", description),
                        ("lot", lot),
                        ("quantity", quantity),
                        ("unit price", unit_price),
                        ("amount", amount)
                    )
                    if not value
                ]
                if missing_fields:
                    print(
                        "[PDF WARNING] Cardinal item "
                        f"{ndc} on page {page_number} "
                        "has unrecognized fields: "
                        + ", ".join(missing_fields)
                    )

                rows.append({
                    "NDC/UPC": ndc,
                    "DESCRIPTION": description,
                    "SIZE/DSG": "",
                    "LOT#": lot,
                    "EXP.DATE": "",
                    "F/P/E": "F",
                    "QTY": quantity,
                    "PARTIAL": "",
                    "UNIT COST": unit_price,
                    "EXTENDED COST": amount,
                    "Quantity": "",
                    "Concatenate": ""
                })

    print(
        "[PDF DEBUG] Cardinal purchase-order-return rows returned: "
        f"{len(rows)}"
    )
    return rows

def parse_henry_schein_debit_memo(pdf_path):
    rows = []
    item_row_pattern = re.compile(r"^\d{3}-\d{4}$")
    vendor_item_pattern = re.compile(r"^\d{10,11}$")
    money_pattern = re.compile(r"^\$?[\d,]+\.\d{2}$")
    aligned_item_row_pattern = re.compile(
        r"^\s*\d{3}-\d{4}[\]\|]?\s+"
        r"(?P<ndc>\d{10,11})[\]\|]?\s+"
        r"(?P<size>\S+)\s+"
        r"(?P<description>.+?)\s+"
        r"(?P<quantity>\d+(?:\.\d+)?)\s+"
        r"\$?(?P<requested_cost>[\d,]+\.\d{2})\s+"
        r"\$?(?P<debit_amount>[\d,]+\.\d{2})"
        r"\s*[\]\|)]?\s*(?:\d{5,}[\]\|)]?\s*[A-Z]?)?\s*$",
        re.IGNORECASE
    )
    expiry_pattern = re.compile(
        r"\bEXP(?:IRY)?\.?\s*[-:#]?\s*"
        r"(\d{1,2}/\d{1,2}/\d{2,4})\b",
        re.IGNORECASE
    )

    def split_table_cells(line):
        return [
            cell.strip()
            for cell in line.strip().strip("|").split("|")
        ]

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            current_row_index = None
            for line in text.splitlines():
                cells = split_table_cells(line)
                if (
                    len(cells) < 9
                    or not item_row_pattern.fullmatch(cells[0])
                    or not vendor_item_pattern.fullmatch(cells[1])
                ):
                    aligned_item_match = aligned_item_row_pattern.fullmatch(line)
                    if aligned_item_match:
                        description = aligned_item_match.group(
                            "description"
                        ).strip()
                        description = re.sub(
                            r"\bINU(?=\s+SDV\b)",
                            "INJ",
                            description,
                            flags=re.IGNORECASE
                        )
                        rows.append({
                            "NDC/UPC": aligned_item_match.group("ndc"),
                            "NDC PREFIX": "",
                            "DESCRIPTION": description,
                            "SIZE/DSG": aligned_item_match.group("size"),
                            "LOT#": "",
                            "EXP.DATE": "",
                            "F/P/E": "",
                            "QTY": aligned_item_match.group("quantity"),
                            "PARTIAL": "",
                            "UNIT COST": aligned_item_match.group(
                                "requested_cost"
                            ).replace(",", ""),
                            "EXTENDED COST": aligned_item_match.group(
                                "debit_amount"
                            ).replace(",", ""),
                            "Quantity": aligned_item_match.group("quantity"),
                            "Concatenate": ""
                        })
                        current_row_index = len(rows) - 1
                        continue
                    if current_row_index is None:
                        continue
                    if re.search(
                        r"(?:NSP#|Serial#|Lot#)",
                        line,
                        re.IGNORECASE
                    ):
                        lot_match = re.search(
                            r"\bLot#\s*:\s*([A-Z0-9-]+)",
                            line,
                            re.IGNORECASE
                        )
                        if lot_match:
                            rows[current_row_index]["LOT#"] = lot_match.group(1)
                    expiry_match = expiry_pattern.search(line)
                    if expiry_match:
                        expiry_date = parse_date_value(expiry_match.group(1))
                        if not pd.isna(expiry_date):
                            rows[current_row_index]["EXP.DATE"] = (
                                expiry_date.strftime("%m/%d/%Y")
                            )
                    continue

                money_cells = [
                    (index, cell)
                    for index, cell in enumerate(cells)
                    if money_pattern.fullmatch(cell)
                ]
                if len(money_cells) < 2:
                    continue
                quantity_index = money_cells[0][0] - 1
                if quantity_index < 4 or not re.fullmatch(
                    r"\d+(?:\.\d+)?",
                    cells[quantity_index]
                ):
                    continue

                quantity = cells[quantity_index]
                requested_cost = money_cells[0][1].replace("$", "").replace(",", "")
                debit_amount = money_cells[1][1].replace("$", "").replace(",", "")
                description = " ".join(
                    cell for cell in cells[4:quantity_index] if cell
                ).strip()
                if not description:
                    continue
                rows.append({
                    "NDC/UPC": cells[1],
                    "NDC PREFIX": "",
                    "DESCRIPTION": description,
                    "SIZE/DSG": cells[2],
                    "LOT#": "",
                    "EXP.DATE": "",
                    "F/P/E": "",
                    "QTY": quantity,
                    "PARTIAL": "",
                    "UNIT COST": requested_cost,
                    "EXTENDED COST": debit_amount,
                    "Quantity": quantity,
                    "Concatenate": ""
                })
                current_row_index = len(rows) - 1

    print(
        f"[PDF DEBUG] Henry Schein debit memo rows returned: {len(rows)}"
    )
    return rows

def parse_manufacturer_packing_slip(
    pdf_path,
    header_lookback=60,
    include_strength_in_description=False
):
    ndc_pattern = re.compile(r"\d{5}-\d{4}-\d{2}|\d{10,11}")
    expiry_pattern = re.compile(r"\d{1,2}/\d{2,4}")
    money_pattern = re.compile(
        r"(?<![\d.])"
        r"(?P<whole>\d[\d,]*(?:\s+\d[\d,]*)*)"
        r"\s*\.\s*(?P<fraction>\d{2})(?!\d)"
    )
    header_aliases = {
        "ndc": {"ndc", "ndcupc"},
        "description": {"description"},
        "cont": {"cont"},
        "strength": {"strength"},
        "lot": {"lot"},
        "expiry": {"exp"},
        "pkg_size": {"pkg"},
        "full_qty": {"full"},
        "partial_qty": {"partial"},
        "price": {"price"},
        "value": {"value"}
    }
    rows = []

    def normalize_header(value):
        return re.sub(r"[^a-z0-9]", "", value.casefold())

    def cell_text(row_words, left, right):
        return " ".join(
            word["text"]
            for word in sorted(
                (
                    word for word in row_words
                    if left <= word["x0"] < right
                ),
                key=lambda word: word["x0"]
            )
        ).strip()

    def parse_money_text(value):
        matches = list(money_pattern.finditer(value))
        if not matches:
            return ""
        match = matches[-1]
        whole = re.sub(r"[\s,]", "", match.group("whole"))
        return f"{whole}.{match.group('fraction')}"

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            ndc_words = [
                word for word in words
                if ndc_pattern.fullmatch(word["text"])
                and len(normalize_ndc(word["text"])) == 11
            ]
            if not ndc_words:
                continue

            first_item_top = min(word["top"] for word in ndc_words)
            header_words = [
                word for word in words
                if (
                    first_item_top - header_lookback
                    <= word["top"]
                    < first_item_top
                )
            ]
            anchors = {}
            for field, aliases in header_aliases.items():
                candidates = [
                    word for word in header_words
                    if normalize_header(word["text"]) in aliases
                    or (
                        field == "ndc"
                        and normalize_header(word["text"]).startswith("ndc")
                    )
                ]
                if candidates:
                    anchors[field] = min(
                        candidates,
                        key=lambda word: (
                            abs(word["top"] - (first_item_top - 35)),
                            word["x0"]
                        )
                    )["x0"]

            required_headers = {
                "ndc", "description", "lot", "expiry", "pkg_size",
                "full_qty", "partial_qty", "price", "value"
            }
            if not required_headers.issubset(anchors):
                print(
                    f"[PDF DEBUG] Manufacturer packing-slip headers missing "
                    f"on page {page_number}: "
                    f"{sorted(required_headers - anchors.keys())}"
                )
                continue

            ordered_anchors = sorted(
                (x_position, field)
                for field, x_position in anchors.items()
            )
            bounds = {
                field: (
                    x_position - 15,
                    (
                        ordered_anchors[index + 1][0] - 15
                        if index + 1 < len(ordered_anchors)
                        else float("inf")
                    )
                )
                for index, (x_position, field) in enumerate(ordered_anchors)
            }

            for ndc_word in sorted(ndc_words, key=lambda word: word["top"]):
                row_words = [
                    word for word in words
                    if abs(word["top"] - ndc_word["top"]) <= 2.5
                ]

                def read_cell(field):
                    left, right = bounds[field]
                    return cell_text(row_words, left, right)

                ndc_digits = normalize_ndc(read_cell("ndc"))
                if len(ndc_digits) != 11:
                    continue
                description = read_cell("description")
                strength = read_cell("strength")
                cont = read_cell("cont")
                lot = read_cell("lot")
                expiry_text = read_cell("expiry")
                package_text = read_cell("pkg_size")
                full_quantity = read_cell("full_qty")
                partial_quantity = read_cell("partial_qty")
                price_text = read_cell("price")
                value_text = read_cell("value")
                expiry_match = expiry_pattern.search(expiry_text)
                unit_cost = parse_money_text(price_text)
                extended_cost = parse_money_text(value_text)
                full_match = re.search(r"\d+(?:\.\d+)?", full_quantity)
                partial_match = re.search(r"\d+(?:\.\d+)?", partial_quantity)

                if not all((
                    description,
                    lot,
                    expiry_match,
                    package_text,
                    unit_cost,
                    extended_cost
                )):
                    continue
                if include_strength_in_description:
                    description = " ".join(
                        part
                        for part in (description, cont, strength)
                        if part
                    )

                expiry_value = expiry_match.group(0)
                if re.fullmatch(r"\d{1,2}/\d{2,4}", expiry_value):
                    month_year_format = (
                        "%m/%y"
                        if len(expiry_value.split("/")[-1]) == 2
                        else "%m/%Y"
                    )
                    expiry_date = pd.to_datetime(
                        expiry_value,
                        format=month_year_format,
                        errors="coerce"
                    )
                    if not pd.isna(expiry_date):
                        expiry_value = (
                            expiry_date + pd.offsets.MonthEnd(0)
                        ).strftime("%m/%d/%Y")

                quantity = (
                    full_match.group(0)
                    if full_match
                    else partial_match.group(0)
                    if partial_match
                    else ""
                )
                package_size_match = re.search(r"\d+(?:\.\d+)?", package_text)
                rows.append({
                    "NDC/UPC": ndc_digits,
                    "NDC PREFIX": "",
                    "DESCRIPTION": description,
                    "SIZE/DSG": (
                        package_size_match.group(0)
                        if package_size_match
                        else package_text
                    ),
                    "LOT#": lot,
                    "EXP.DATE": expiry_value,
                    "F/P/E": (
                        "F" if full_match
                        else "P" if partial_match
                        else ""
                    ),
                    "QTY": full_match.group(0) if full_match else "",
                    "PARTIAL": partial_match.group(0) if partial_match else "",
                    "UNIT COST": unit_cost,
                    "EXTENDED COST": extended_cost,
                    "Quantity": quantity,
                    "Concatenate": ""
                })

    print(
        "[PDF DEBUG] Manufacturer packing-slip rows returned: "
        f"{len(rows)}"
    )
    if not rows:
        print(
            "[PDF DEBUG] Manufacturer packing-slip column parser found no "
            "rows; trying a wider header-driven column scan."
        )
        column_aliases = {
            "ndc": {"ndc", "ndcupc"},
            "description": {"description"},
            "cont": {"cont"},
            "strength": {"strength"},
            "lot": {"lot"},
            "expiry": {"exp", "expiry"},
            "pkg_size": {"pkg", "size"},
            "full_qty": {"full"},
            "partial_qty": {"partial"},
            "price": {"price"},
            "value": {"value"}
        }

        with pdfplumber.open(pdf_path) as pdf:
            for page_number, page in enumerate(pdf.pages, start=1):
                words = page.extract_words(x_tolerance=2, y_tolerance=3)
                item_words = [
                    word for word in words
                    if ndc_pattern.fullmatch(word["text"])
                    and len(normalize_ndc(word["text"])) == 11
                ]
                if not item_words:
                    continue
                first_item_top = min(word["top"] for word in item_words)
                header_words = [
                    word for word in words
                    if first_item_top - 160 <= word["top"] < first_item_top
                ]
                anchors = {}
                for field, aliases in column_aliases.items():
                    candidates = [
                        word for word in header_words
                        if normalize_header(word["text"]) in aliases
                        or (
                            field == "ndc"
                            and normalize_header(word["text"]).startswith("ndc")
                        )
                    ]
                    if candidates:
                        nearest_top = min(
                            abs(word["top"] - (first_item_top - 35))
                            for word in candidates
                        )
                        nearest_candidates = [
                            word for word in candidates
                            if abs(
                                abs(word["top"] - (first_item_top - 35))
                                - nearest_top
                            ) <= 3
                        ]
                        anchors[field] = min(
                            nearest_candidates,
                            key=lambda word: word["x0"]
                        )["x0"]
                required = {
                    "ndc", "description", "lot", "expiry", "pkg_size",
                    "full_qty", "partial_qty", "price", "value"
                }
                if not required.issubset(anchors):
                    print(
                        "[PDF DEBUG] Wider manufacturer packing-slip "
                        f"headers missing on page {page_number}: "
                        f"{sorted(required - anchors.keys())}"
                    )
                    continue
                ordered_anchors = sorted(
                    (position, field)
                    for field, position in anchors.items()
                )
                bounds = {
                    field: (
                        (
                            ordered_anchors[index - 1][0] + position
                        ) / 2 if index else float("-inf"),
                        (
                            position + ordered_anchors[index + 1][0]
                        ) / 2 if index + 1 < len(ordered_anchors)
                        else float("inf")
                    )
                    for index, (position, field)
                    in enumerate(ordered_anchors)
                }

                def read_column(row_words, field):
                    left, right = bounds[field]
                    return " ".join(
                        word["text"]
                        for word in sorted(
                            (
                                word for word in row_words
                                if left
                                <= (word["x0"] + word["x1"]) / 2
                                < right
                            ),
                            key=lambda word: word["x0"]
                        )
                    ).strip()

                page_rows = []
                for ndc_word in sorted(item_words, key=lambda item: item["top"]):
                    row_words = [
                        word for word in words
                        if abs(word["top"] - ndc_word["top"]) <= 3
                    ]
                    ndc_digits = normalize_ndc(read_column(row_words, "ndc"))
                    description = read_column(row_words, "description")
                    lot = read_column(row_words, "lot")
                    expiry_text = read_column(row_words, "expiry")
                    expiry_match = expiry_pattern.search(expiry_text)
                    package_text = read_column(row_words, "pkg_size")
                    full_text = read_column(row_words, "full_qty")
                    partial_text = read_column(row_words, "partial_qty")
                    unit_cost = parse_money_text(
                        read_column(row_words, "price")
                    )
                    extended_cost = parse_money_text(
                        read_column(row_words, "value")
                    )
                    full_match = re.search(
                        r"\d+(?:\.\d+)?",
                        full_text
                    )
                    partial_match = re.search(
                        r"\d+(?:\.\d+)?",
                        partial_text
                    )
                    if not all((
                        len(ndc_digits) == 11,
                        description,
                        lot,
                        expiry_match,
                        package_text,
                        unit_cost,
                        extended_cost
                    )):
                        continue

                    if include_strength_in_description:
                        description = " ".join(
                            part for part in (
                                description,
                                read_column(row_words, "cont"),
                                read_column(row_words, "strength")
                            ) if part
                        )
                    expiry_value = expiry_match.group(0)
                    expiry_date = pd.to_datetime(
                        expiry_value,
                        format=(
                            "%m/%y"
                            if len(expiry_value.split("/")[-1]) == 2
                            else "%m/%Y"
                        ),
                        errors="coerce"
                    )
                    if not pd.isna(expiry_date):
                        expiry_value = (
                            expiry_date + pd.offsets.MonthEnd(0)
                        ).strftime("%m/%d/%Y")
                    package_match = re.search(
                        r"\d+(?:\.\d+)?",
                        package_text
                    )
                    page_rows.append({
                        "NDC/UPC": ndc_digits,
                        "NDC PREFIX": "",
                        "DESCRIPTION": description,
                        "SIZE/DSG": (
                            package_match.group(0)
                            if package_match else package_text
                        ),
                        "LOT#": lot,
                        "EXP.DATE": expiry_value,
                        "F/P/E": "F" if full_match else (
                            "P" if partial_match else ""
                        ),
                        "QTY": full_match.group(0) if full_match else "",
                        "PARTIAL": (
                            partial_match.group(0) if partial_match else ""
                        ),
                        "UNIT COST": unit_cost,
                        "EXTENDED COST": extended_cost,
                        "Quantity": (
                            full_match.group(0) if full_match
                            else partial_match.group(0) if partial_match
                            else ""
                        ),
                        "Concatenate": ""
                    })
                if page_rows:
                    print(
                        "[PDF DEBUG] Wider header-driven column parser "
                        f"returned {len(page_rows)} rows on page "
                        f"{page_number}."
                    )
                    rows.extend(page_rows)
        if rows:
            print(
                "[PDF DEBUG] Manufacturer packing-slip rows recovered "
                f"by wider header scan: {len(rows)}"
            )
    if not rows:
        print(
            "[PDF DEBUG] Manufacturer packing-slip column parser found no "
            "rows; trying text-line parsing."
        )
        row_start = re.compile(
            r"^\s*(?P<ndc>\d{5}-\d{3,4}-\d{1,2}"
            r"(?:\s+[Il])?|\d{10,11})\s+(?P<body>.+?)\s*$"
        )
        expiry_pattern = re.compile(r"(?<!\d)(\d{1,2}/\d{2,4})(?!\d)")
        lot_pattern = re.compile(
            r"(?P<lot>(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)"
            r"[A-Z0-9]{4,12})\s*$",
            re.IGNORECASE
        )

        def parse_money_fragment(value):
            cleaned = re.sub(r"[\s,$]", "", value).upper()
            cleaned = cleaned.replace("I", "1").replace("L", "1")
            if re.fullmatch(r"\d+", cleaned):
                return f"{int(cleaned) / 100:.2f}"
            if re.fullmatch(r"\d+\.\d{2}", cleaned):
                return cleaned
            return ""

        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = extract_page_text(page)
                if not page_text:
                    continue
                for line in page_text.splitlines():
                    match = row_start.match(line)
                    if not match:
                        continue
                    ndc_text = re.sub(
                        r"\s+",
                        "",
                        match.group("ndc").upper()
                    ).replace("I", "1").replace("L", "1")
                    ndc_digits = normalize_ndc(ndc_text)
                    if len(ndc_digits) not in {10, 11}:
                        continue

                    body = match.group("body").strip()
                    expiry_match = expiry_pattern.search(body)
                    if not expiry_match:
                        continue
                    before_expiry = body[:expiry_match.start()].strip()
                    lot_match = lot_pattern.search(before_expiry)
                    if not lot_match:
                        continue
                    lot = lot_match.group("lot")
                    before_lot = before_expiry[:lot_match.start()].strip()
                    before_lot_money = list(re.finditer(
                        r"(?<![\w/])\$?\s*\d[\d,]*\.\d{2}(?!\d)",
                        before_lot
                    ))
                    after_expiry = body[expiry_match.end():].strip()
                    after_expiry = re.sub(
                        r"(?<![A-Z0-9])[Il](?=\s*(?:ML|EA|EACH|TAB|CAP)\b)",
                        "1",
                        after_expiry,
                        flags=re.IGNORECASE
                    )
                    if before_lot_money:
                        unit_price_match = before_lot_money[-1]
                        unit_cost = parse_money_fragment(
                            unit_price_match.group(0)
                        )
                        before_package = before_lot[
                            :unit_price_match.start()
                        ].strip()
                        package_match = re.search(
                            r"(?P<size>\d+(?:\.\d+)?)"
                            r"\s*(?:ML|EA|EACH|TAB|CAP)?\s*$",
                            before_package
                        )
                        if not package_match:
                            continue
                        package_size = package_match.group("size")
                        description = before_package[
                            :package_match.start()
                        ].strip()
                        quantity_match = re.match(
                            r"(?P<qty>\d+(?:\.\d+)?)",
                            after_expiry
                        )
                        if not quantity_match:
                            continue
                        quantity = quantity_match.group("qty")
                        amount_text = after_expiry[
                            quantity_match.end():
                        ].strip()
                        extended_cost = (
                            parse_money_fragment(amount_text)
                            if amount_text
                            else ""
                        )
                    else:
                        description = before_lot
                        quantity_match = re.match(
                            r"(?P<size>\d+(?:\.\d+)?)\s*"
                            r"(?:ML|EA|EACH|TAB|CAP)?\s+"
                            r"(?P<qty>\d+(?:\.\d+)?)"
                            r"(?P<tail>.*)$",
                            after_expiry,
                            re.IGNORECASE
                        )
                        if not quantity_match:
                            continue
                        package_size = quantity_match.group("size")
                        quantity = quantity_match.group("qty")
                        amount_text = quantity_match.group("tail").strip()
                        amount_tokens = amount_text.split()
                        if len(amount_tokens) >= 2:
                            unit_cost = parse_money_fragment(
                                " ".join(amount_tokens[:-1])
                            )
                            extended_cost = parse_money_fragment(
                                amount_tokens[-1]
                            )
                        else:
                            unit_cost = ""
                            extended_cost = parse_money_fragment(amount_text)
                    description = re.sub(
                        r"\b[Il](?=\d)",
                        "1",
                        description,
                        flags=re.IGNORECASE
                    )
                    description = re.sub(
                        r"(?<=\s)[Il](?=\s|$)",
                        "1",
                        description
                    ).strip()
                    if (
                        not description
                        or not package_size
                        or not extended_cost
                    ):
                        continue
                    if not unit_cost:
                        continue

                    expiry_value = expiry_match.group(1)
                    expiry_date = pd.to_datetime(
                        expiry_value,
                        format=(
                            "%m/%y"
                            if len(expiry_value.split("/")[-1]) == 2
                            else "%m/%Y"
                        ),
                        errors="coerce"
                    )
                    if not pd.isna(expiry_date):
                        expiry_value = (
                            expiry_date + pd.offsets.MonthEnd(0)
                        ).strftime("%m/%d/%Y")
                    rows.append({
                        "NDC/UPC": ndc_digits,
                        "NDC PREFIX": "",
                        "DESCRIPTION": description,
                        "SIZE/DSG": package_size,
                        "LOT#": lot,
                        "EXP.DATE": expiry_value,
                        "F/P/E": "F",
                        "QTY": quantity,
                        "PARTIAL": "",
                        "UNIT COST": unit_cost,
                        "EXTENDED COST": extended_cost,
                        "Quantity": quantity,
                        "Concatenate": ""
                    })
        if not rows:
            print(
                "[PDF DEBUG] Text-line parser found no rows; "
                "trying the shared header-driven parser."
            )
            rows = parse_header_driven_pdf(pdf_path)
    for row in rows:
        lot = str(row.get("LOT#") or "").strip()
        lot_match = re.search(
            r"(?<![A-Z0-9])([A-Z0-9][A-Z0-9-]{3,11})\s*$",
            lot,
            re.IGNORECASE
        )
        lot_code = lot_match.group(1) if lot_match else ""
        if (
            lot_code
            and re.search(r"[A-Z]", lot_code, re.IGNORECASE)
            and re.search(r"\d", lot_code)
        ):
            row["LOT#"] = lot_code
        else:
            row["LOT#"] = ""
    return rows

def parse_npr_debit_memo(pdf_path):
    header_aliases = {
        "ndc": {"ndc"},
        "description": {"product"},
        "strength": {"strength"},
        "quantity": {"qty"},
        "contents": {"contents"},
        "dea": {"class"},
        "expiry": {"exp"},
        "lot": {"lot"}
    }
    ndc_pattern = re.compile(r"\d{10,11}")
    amount_pattern = re.compile(r"\$?[\d,]+\.\d{2}")
    month_expiry_pattern = re.compile(r"\d{1,2}/\d{2,4}")
    rows = []

    def group_words_by_line(words):
        lines = []
        for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
            line = next(
                (
                    candidate for candidate in lines
                    if abs(candidate[0]["top"] - word["top"]) <= 2.5
                ),
                None
            )
            if line is None:
                lines.append([word])
            else:
                line.append(word)
        return lines

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            ndc_words = [
                word for word in words
                if ndc_pattern.fullmatch(word["text"])
                and len(normalize_ndc(word["text"])) == 11
            ]
            if not ndc_words:
                continue

            first_item_top = min(word["top"] for word in ndc_words)
            header_words = [
                word for word in words
                if first_item_top - 70 <= word["top"] < first_item_top
            ]
            anchors = {}
            for field, aliases in header_aliases.items():
                matching = [
                    word for word in header_words
                    if re.sub(r"[^a-z0-9]", "", word["text"].casefold())
                    in aliases
                ]
                if matching:
                    anchors[field] = min(
                        matching,
                        key=lambda word: (
                            abs(word["top"] - (first_item_top - 14)),
                            word["x0"]
                        )
                    )["x0"]
            required = set(header_aliases)
            if not required.issubset(anchors):
                print(
                    "[PDF DEBUG] NPR debit memo table headers not found: "
                    f"{sorted(required - anchors.keys())}"
                )
                continue

            ordered_anchors = sorted(
                (x_position, field)
                for field, x_position in anchors.items()
            )
            column_bounds = {
                field: (
                    x_position - 10,
                    (
                        ordered_anchors[index + 1][0] - 10
                        if index + 1 < len(ordered_anchors)
                        else float("inf")
                    )
                )
                for index, (x_position, field) in enumerate(ordered_anchors)
            }
            detail_lines = group_words_by_line(words)

            for ndc_word in sorted(ndc_words, key=lambda item: item["top"]):
                row_words = [
                    word for word in words
                    if abs(word["top"] - ndc_word["top"]) <= 2.5
                ]

                def column_text(field, source_words=row_words):
                    left, right = column_bounds[field]
                    return " ".join(
                        word["text"]
                        for word in sorted(
                            (
                                word for word in source_words
                                if left <= word["x0"] < right
                            ),
                            key=lambda word: word["x0"]
                        )
                    ).strip()

                ndc = normalize_ndc(column_text("ndc"))
                description = column_text("description")
                strength = column_text("strength")
                quantity_text = column_text("quantity")
                contents = column_text("contents")
                expiry_text = column_text("expiry")
                lot = column_text("lot")
                expiry_match = month_expiry_pattern.search(expiry_text)
                quantity_match = re.search(r"\d+(?:\.\d+)?", quantity_text)
                if not all((ndc, description, contents, lot, expiry_match, quantity_match)):
                    continue

                detail_row = next(
                    (
                        line for line in detail_lines
                        if ndc_word["top"] + 5
                        <= min(word["top"] for word in line)
                        <= ndc_word["top"] + 13
                        and any(
                            "unit" in word["text"].casefold()
                            for word in line
                        )
                        and any(
                            "amount" in word["text"].casefold()
                            for word in line
                        )
                    ),
                    []
                )
                amounts = [
                    word["text"].replace("$", "").replace(",", "")
                    for word in sorted(detail_row, key=lambda item: item["x0"])
                    if amount_pattern.fullmatch(word["text"])
                ]
                if len(amounts) < 2:
                    print(
                        f"[PDF DEBUG] NPR item {ndc} is missing unit/amount values"
                    )
                    continue

                expiry_value = expiry_match.group(0)
                month_year_format = (
                    "%m/%y"
                    if len(expiry_value.split("/")[-1]) == 2
                    else "%m/%Y"
                )
                expiry_date = pd.to_datetime(
                    expiry_value,
                    format=month_year_format,
                    errors="coerce"
                )
                if pd.isna(expiry_date):
                    continue
                expiry_value = (
                    expiry_date + pd.offsets.MonthEnd(0)
                ).strftime("%m/%d/%Y")
                quantity = quantity_match.group(0)

                rows.append({
                    "NDC/UPC": ndc,
                    "NDC PREFIX": "",
                    "DESCRIPTION": f"{description} {strength}".strip(),
                    "SIZE/DSG": contents,
                    "LOT#": lot,
                    "EXP.DATE": expiry_value,
                    "F/P/E": "F",
                    "QTY": quantity,
                    "PARTIAL": "",
                    "UNIT COST": amounts[0],
                    "EXTENDED COST": amounts[1],
                    "Quantity": quantity,
                    "Concatenate": ""
                })

    print(f"[PDF DEBUG] NPR debit memo rows returned: {len(rows)}")
    return rows

def parse_mhb_return_goods_invoice(
    pdf_path,
    force_units_in_pkg=False
):
    header_aliases = {
        "ndc": {"ndc", "ndcupc"},
        "description": {"description"},
        "ctrl": {"ctrl", "control"},
        "strength": {"strength"},
        "lot": {"lot"},
        "expiry": {"exp", "expiry"},
        "pkg_size": {"size", "pkg", "pack", "pkgsize", "packsize"},
        "units_in_pkg": {
            "units",
            "unitsinpkg",
            "unitspkg",
            "unitsperpkg",
            "unitperpkg"
        },
        "full": {"full", "fullqty", "fullquantity"},
        "partial": {"partial", "partialqty", "partialquantity"},
        "price": {"price"},
        "value": {"value"}
    }

    def normalized_word(value):
        return re.sub(r"[^A-Z0-9]", "", value.upper())

    rows = []
    pages_with_units_in_pkg_column = set()
    last_headers = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            ndc_words = [
                word for word in words
                if re.fullmatch(r"\d{10,11}", word["text"])
            ]
            if not ndc_words:
                continue

            if force_units_in_pkg:
                pages_with_units_in_pkg_column.add(page_number)

            first_item_top = min(word["top"] for word in ndc_words)
            header_words = [
                word for word in words
                if first_item_top - 180 <= word["top"] < first_item_top - 20
            ]
            headers = {}
            for field, aliases in header_aliases.items():
                candidates = [
                    word for word in header_words
                    if (
                        normalized_word(word["text"]) in aliases
                        or (
                            field == "units_in_pkg"
                            and normalized_word(word["text"]).startswith(
                                "UNITSIN"
                            )
                        )
                    )
                ]
                if field == "pkg_size":
                    size_candidates = [
                        word for word in candidates
                        if normalized_word(word["text"]) == "size"
                    ]
                    if size_candidates:
                        candidates = size_candidates
                if candidates:
                    header = min(
                        candidates,
                        key=lambda word: abs(
                            word["top"] - (first_item_top - 60)
                        )
                    )
                    headers[field] = {
                        "center": (header["x0"] + header["x1"]) / 2,
                        "x0": header["x0"]
                    }

            if (
                "units_in_pkg" not in headers
                and "pkg_size" in headers
                and "full" in headers
            ):
                pkg_size_center = headers["pkg_size"]["center"]
                full_center = headers["full"]["center"]
                units_pkg_candidates = [
                    word for word in header_words
                    if normalized_word(word["text"]) == "PKG"
                    and pkg_size_center
                    < (word["x0"] + word["x1"]) / 2
                    < full_center
                ]
                if units_pkg_candidates:
                    units_pkg_header = max(
                        units_pkg_candidates,
                        key=lambda word: (word["x0"] + word["x1"]) / 2
                    )
                    headers["units_in_pkg"] = {
                        "center": (
                            units_pkg_header["x0"]
                            + units_pkg_header["x1"]
                        ) / 2,
                        "x0": units_pkg_header["x0"]
                    }

            if "units_in_pkg" in headers:
                pages_with_units_in_pkg_column.add(page_number)

            if "units_in_pkg" in headers:
                units_x = headers["units_in_pkg"]["center"]
                header_target_top = first_item_top - 60

                def nearest_header(aliases, min_x=None, max_x=None, rightmost=False):
                    candidates = [
                        word for word in header_words
                        if normalized_word(word["text"]) in aliases
                        and (
                            min_x is None
                            or (word["x0"] + word["x1"]) / 2 > min_x
                        )
                        and (
                            max_x is None
                            or (word["x0"] + word["x1"]) / 2 < max_x
                        )
                    ]
                    if not candidates:
                        return None
                    nearest_top = min(
                        abs(word["top"] - header_target_top)
                        for word in candidates
                    )
                    candidates = [
                        word for word in candidates
                        if abs(word["top"] - header_target_top) == nearest_top
                    ]
                    header = (
                        max(candidates, key=lambda word: word["x0"])
                        if rightmost
                        else min(candidates, key=lambda word: word["x0"])
                    )
                    return {
                        "center": (header["x0"] + header["x1"]) / 2,
                        "x0": header["x0"]
                    }

                pkg_header = nearest_header(
                    {"size"},
                    max_x=units_x,
                    rightmost=True
                ) or nearest_header(
                    {"pkg", "pack"},
                    max_x=units_x,
                    rightmost=True
                )
                if pkg_header:
                    headers["pkg_size"] = pkg_header

                partial_x = headers["partial"]["center"]
                full_header = nearest_header(
                    {"full"},
                    min_x=units_x,
                    max_x=partial_x
                )
                if full_header:
                    headers["full"] = full_header

                units_pkg_header = nearest_header(
                    {"pkg"},
                    min_x=headers["pkg_size"]["center"],
                    max_x=headers["full"]["center"],
                    rightmost=True
                )
                if units_pkg_header:
                    headers["units_in_pkg"] = units_pkg_header

                partial_header = nearest_header(
                    {"partial"},
                    min_x=headers["full"]["center"]
                )
                if partial_header:
                    headers["partial"] = partial_header

                qty_headers = [
                    word for word in header_words
                    if normalized_word(word["text"]) == "qty"
                    and units_x
                    < (word["x0"] + word["x1"]) / 2
                    < headers["price"]["center"]
                ]
                if len(qty_headers) >= 2:
                    full_qty_header = min(
                        qty_headers,
                        key=lambda word: abs(
                            (word["x0"] + word["x1"]) / 2
                            - headers["full"]["center"]
                        )
                    )
                    qty_headers.remove(full_qty_header)
                    partial_qty_header = min(
                        qty_headers,
                        key=lambda word: abs(
                            (word["x0"] + word["x1"]) / 2
                            - headers["partial"]["center"]
                        )
                    )
                    for field, label_header, qty_header in (
                        ("full", full_header, full_qty_header),
                        ("partial", partial_header, partial_qty_header)
                    ):
                        label_word = label_header or qty_header
                        headers[field] = {
                            "center": (
                                min(label_word["x0"], qty_header["x0"])
                                + max(label_word["x1"], qty_header["x1"])
                            ) / 2,
                            "x0": min(label_word["x0"], qty_header["x0"])
                        }

            required_headers = set(header_aliases) - {"units_in_pkg"}
            missing_headers = required_headers - headers.keys()
            if missing_headers and last_headers:
                headers = {
                    field: dict(header)
                    for field, header in last_headers.items()
                }
                missing_headers = required_headers - headers.keys()
            if missing_headers:
                print(
                    "[PDF DEBUG] MHB return-goods headers missing on page "
                    f"{page_number}: {sorted(missing_headers)}"
                )
                continue
            last_headers = {
                field: dict(header)
                for field, header in headers.items()
            }
            if "units_in_pkg" in headers:
                pages_with_units_in_pkg_column.add(page_number)

            ordered_headers = sorted(
                (header["center"], field)
                for field, header in headers.items()
            )
            bounds = {}
            for index, (center, field) in enumerate(ordered_headers):
                bounds[field] = (
                    (
                        ordered_headers[index - 1][0] + center
                    ) / 2 if index else float("-inf"),
                    (
                        center + ordered_headers[index + 1][0]
                    ) / 2 if index + 1 < len(ordered_headers)
                    else float("inf")
                )

            quantity_headers = sorted(
                (
                    (header["center"], field)
                    for field, header in headers.items()
                    if field in {
                        "pkg_size",
                        "units_in_pkg",
                        "full",
                        "partial",
                        "price"
                    }
                )
            )
            for index, (center, field) in enumerate(quantity_headers):
                if field in {"pkg_size", "units_in_pkg", "full", "partial"}:
                    right = (
                        (
                            center + quantity_headers[index + 1][0]
                        ) / 2
                        if index + 1 < len(quantity_headers)
                        else float("inf")
                    )
                    left = (
                        (
                            quantity_headers[index - 1][0] + center
                        ) / 2
                        if index
                        else float("-inf")
                    )
                    bounds[field] = (left, right)

            ndc_left, ndc_right = bounds["ndc"]
            item_words = sorted(
                (
                    word for word in ndc_words
                    if word["top"] >= first_item_top
                    and ndc_left
                    <= (word["x0"] + word["x1"]) / 2
                    < ndc_right
                ),
                key=lambda word: word["top"]
            )
            for item_index, ndc_word in enumerate(item_words):
                next_ndc_top = (
                    item_words[item_index + 1]["top"]
                    if item_index + 1 < len(item_words)
                    else ndc_word["top"] + 60
                )
                row_bottom = min(
                    next_ndc_top,
                    ndc_word["top"] + 60
                )
                next_row_prefix_words = [
                    word for word in words
                    if (
                        ndc_word["top"] < word["top"] < row_bottom
                        and (
                            ndc_left - 5
                            <= (word["x0"] + word["x1"]) / 2
                            < ndc_right
                        )
                        and re.fullmatch(
                            r"[A-Z]{2}-?",
                            re.sub(
                                r"\s+",
                                "",
                                word["text"].upper()
                            ).replace("–", "-").replace("—", "-")
                        )
                    )
                ]
                if next_row_prefix_words:
                    row_bottom = min(
                        row_bottom,
                        min(word["top"] for word in next_row_prefix_words)
                    )
                row_words = [
                    word for word in words
                    if (
                        ndc_word["top"] - 3
                        <= word["top"]
                        < row_bottom
                    )
                ]
                wrapped_prefix_words = [
                    word for word in words
                    if (
                        0 < ndc_word["top"] - word["top"] <= 60
                        and (
                            ndc_left - 5
                            <= (word["x0"] + word["x1"]) / 2
                            < ndc_right
                        )
                        and re.fullmatch(
                            r"[A-Z]{2}-?",
                            re.sub(
                                r"\s+",
                                "",
                                word["text"].upper()
                            ).replace("–", "-").replace("—", "-")
                        )
                        and not any(
                            word["top"] < other_ndc["top"]
                            < ndc_word["top"]
                            and ndc_left
                            <= (
                                other_ndc["x0"] + other_ndc["x1"]
                            ) / 2
                            < ndc_right
                            for other_ndc in ndc_words
                        )
                    )
                ]
                if wrapped_prefix_words:
                    prefix_top = max(
                        word["top"] for word in wrapped_prefix_words
                    )
                    row_words.extend(
                        word for word in words
                        if abs(word["top"] - prefix_top) <= 3
                    )

                def cell_text(field):
                    left, right = bounds[field]
                    return " ".join(
                        word["text"]
                        for word in sorted(
                            (
                                word for word in row_words
                                if left
                                <= (word["x0"] + word["x1"]) / 2
                                < right
                            ),
                            key=lambda word: word["x0"]
                        )
                    ).strip()

                description = " ".join(
                    part for part in (
                        cell_text("description"),
                        cell_text("ctrl"),
                        cell_text("strength")
                    ) if part
                )
                ndc_prefix_match = re.search(
                    r"(?<![A-Z])([A-Z]{2})\s*[-–—]\s*",
                    cell_text("ndc"),
                    re.IGNORECASE
                )
                ndc_prefix = (
                    ndc_prefix_match.group(1).upper()
                    if ndc_prefix_match
                    else ""
                )
                lot = cell_text("lot")
                expiry_match = re.search(
                    r"\d{1,2}/\d{2,4}",
                    cell_text("expiry")
                )
                if not description or not lot or not expiry_match:
                    continue

                def quantity_column_text(field):
                    next_field = {
                        "full": "partial",
                        "partial": "price"
                    }.get(field)
                    if next_field is None:
                        return cell_text(field)
                    left = headers[field]["x0"] - 3
                    right = headers[next_field]["x0"] - 3
                    return " ".join(
                        word["text"]
                        for word in sorted(
                            (
                                word for word in row_words
                                if left
                                <= (word["x0"] + word["x1"]) / 2
                                < right
                            ),
                            key=lambda word: word["x0"]
                        )
                    ).strip()

                def numeric_value(field):
                    match = re.search(
                        r"\d+(?:\.\d+)?",
                        quantity_column_text(field)
                        if field in {"full", "partial"}
                        else cell_text(field)
                    )
                    return match.group(0) if match else ""

                def money_value(field):
                    match = re.search(
                        r"\$?\s*([\d,]+\.\d{2})",
                        cell_text(field)
                    )
                    return (
                        match.group(1).replace(",", "")
                        if match else ""
                    )

                expiry_value = expiry_match.group(0)
                expiry_format = (
                    "%m/%y"
                    if len(expiry_value.split("/")[-1]) == 2
                    else "%m/%Y"
                )
                expiry_date = pd.to_datetime(
                    expiry_value,
                    format=expiry_format,
                    errors="coerce"
                )
                if not pd.isna(expiry_date):
                    expiry_value = (
                        expiry_date + pd.offsets.MonthEnd(0)
                    ).strftime("%m/%d/%Y")

                row = {
                    "NDC/UPC": ndc_word["text"],
                    "NDC PREFIX": ndc_prefix,
                    "DESCRIPTION": description,
                    "SIZE/DSG": numeric_value("pkg_size"),
                    "LOT#": lot,
                    "EXP.DATE": expiry_value,
                    "F/P/E": "F",
                    "QTY": numeric_value("full"),
                    "PARTIAL": numeric_value("partial"),
                    "UNIT COST": money_value("price"),
                    "EXTENDED COST": money_value("value"),
                    "Quantity": "",
                    "Concatenate": ""
                }
                rows.append(row)

    text_rows = []
    has_units_in_pkg_column = False
    row_pattern = re.compile(
        r"^\s*(?:(?P<ndc_prefix>[A-Z]{2})\s*-\s*)?"
        r"(?P<ndc>\d{10,11})\s+"
        r"(?P<before_expiry>.+?)\s+"
        r"(?P<expiry>\d{1,2}/\d{4})\s+"
        r"(?P<quantities>.*?)\s+"
        r"\$?(?P<unit_price>[\d,]+\.\d{2})\s+"
        r"\$?(?P<extended_cost>[\d,]+\.\d{2})"
        r"(?:\s+(?P<trailing_description>"
        r"[A-Za-z][A-Za-z0-9'/%-]*"
        r"(?:\s+[A-Za-z][A-Za-z0-9'/%-]*)*))?\s*$",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            if not text:
                continue
            normalized_page_text = re.sub(
                r"[^a-z0-9]+",
                " ",
                text.casefold()
            )
            compact_page_text = re.sub(
                r"[^a-z0-9]+",
                "",
                text.casefold()
            )
            page_has_units_in_pkg_column = re.search(
                r"\bunits?\s+in\s+pkg\b",
                normalized_page_text
            ) is not None or re.search(
                r"units?inpkg",
                compact_page_text
            ) is not None or (
                page_number in pages_with_units_in_pkg_column
            )
            has_units_in_pkg_column = (
                has_units_in_pkg_column or page_has_units_in_pkg_column
            )
            item_lines = []
            current_item_lines = []
            pending_prefix_line = ""
            item_start_pattern = re.compile(
                r"^\s*(?:[A-Z]{2}\s*-\s*)?\d{10,11}\b"
            )
            for page_line in text.splitlines():
                prefix_line_match = re.match(
                    r"^\s*(?P<prefix>[A-Z]{2})\s*-\s*"
                    r"(?P<details>.*?)\s*$",
                    page_line
                )
                if (
                    prefix_line_match
                    and not re.search(r"\b\d{10,11}\b", page_line)
                ):
                    pending_prefix_line = page_line
                    continue

                if item_start_pattern.match(page_line):
                    if current_item_lines:
                        item_lines.append(" ".join(current_item_lines))
                    item_line = page_line
                    ndc_line_match = re.match(
                        r"^\s*(?P<ndc>\d{10,11})\b(?P<details>.*)$",
                        page_line
                    )
                    if pending_prefix_line and ndc_line_match:
                        prefix_match = re.match(
                            r"^\s*(?P<prefix>[A-Z]{2})\s*-\s*"
                            r"(?P<details>.*?)\s*$",
                            pending_prefix_line
                        )
                        if prefix_match:
                            prefix_details = prefix_match.group(
                                "details"
                            ).strip()
                            ndc_details = ndc_line_match.group(
                                "details"
                            ).strip()
                            item_line = " ".join(
                                part for part in (
                                    f"{prefix_match.group('prefix')} - "
                                    f"{ndc_line_match.group('ndc')}",
                                    prefix_details,
                                    ndc_details
                                )
                                if part
                            )
                    pending_prefix_line = ""
                    current_item_lines = [item_line]
                elif current_item_lines:
                    current_item_lines.append(page_line)

                if current_item_lines:
                    candidate_line = " ".join(current_item_lines)
                    if row_pattern.match(candidate_line):
                        item_lines.append(candidate_line)
                        current_item_lines = []
            if current_item_lines:
                item_lines.append(" ".join(current_item_lines))

            for line in item_lines:
                match = row_pattern.match(line)
                if not match:
                    continue

                before_expiry = match.group("before_expiry").split()
                if len(before_expiry) < 2:
                    continue
                lot = before_expiry[-1]
                description = " ".join(before_expiry[:-1])
                trailing_description = match.group(
                    "trailing_description"
                )
                if trailing_description:
                    description_parts = description.split()
                    continuation_parts = trailing_description.split()
                    insertion_index = next(
                        (
                            index
                            for index, part in enumerate(description_parts)
                            if re.fullmatch(r"\d+(?:\.\d+)?", part)
                        ),
                        len(description_parts)
                    )
                    description_parts[insertion_index:insertion_index] = (
                        continuation_parts
                    )
                    description = " ".join(description_parts)
                quantity_tokens = re.findall(
                    r"\d+(?:\.\d+)?",
                    match.group("quantities")
                )
                package_size = quantity_tokens[0] if quantity_tokens else ""
                units_in_pkg = (
                    quantity_tokens[1]
                    if page_has_units_in_pkg_column
                    and len(quantity_tokens) > 1
                    else ""
                )
                quantity_offset = 1
                if page_has_units_in_pkg_column and len(quantity_tokens) > 1:
                    # The second value is Units in PKG, not Full Qty.
                    quantity_offset = 2
                full_quantity = ""
                partial_quantity = ""
                item_quantities = quantity_tokens[
                    quantity_offset:
                ]
                if len(item_quantities) >= 2:
                    full_quantity, partial_quantity = item_quantities[:2]
                elif item_quantities:
                    quantity = item_quantities[0]
                    try:
                        unit_price = float(
                            match.group("unit_price").replace(",", "")
                        )
                        extended_cost = float(
                            match.group("extended_cost").replace(",", "")
                        )
                        package_value = float(package_size)
                        quantity_value = float(quantity)
                        if unit_price <= 0 or package_value <= 0:
                            raise ValueError(
                                "Unit price and package size must be positive"
                            )
                        extended_units = extended_cost / unit_price
                        full_error = abs(extended_units - quantity_value)
                        partial_error = abs(
                            extended_units * package_value - quantity_value
                        )
                        if partial_error < full_error:
                            partial_quantity = quantity
                        else:
                            full_quantity = quantity
                    except (TypeError, ValueError, ZeroDivisionError):
                        full_quantity = quantity

                expiry_value = match.group("expiry")
                expiry_date = pd.to_datetime(
                    expiry_value,
                    format="%m/%Y",
                    errors="coerce"
                )
                if not pd.isna(expiry_date):
                    expiry_value = (
                        expiry_date + pd.offsets.MonthEnd(0)
                    ).strftime("%m/%d/%Y")

                row = {
                    "NDC/UPC": match.group("ndc"),
                    "NDC PREFIX": (
                        match.group("ndc_prefix") or ""
                    ).upper(),
                    "DESCRIPTION": description,
                    "SIZE/DSG": package_size,
                    "LOT#": lot,
                    "EXP.DATE": expiry_value,
                    "F/P/E": "F",
                    "QTY": full_quantity,
                    "PARTIAL": partial_quantity,
                    "UNIT COST": match.group("unit_price").replace(",", ""),
                    "EXTENDED COST": match.group(
                        "extended_cost"
                    ).replace(",", ""),
                    "Quantity": "",
                    "Concatenate": ""
                }
                text_rows.append(row)

    def normalized_row_value(row, *fields):
        value = next(
            (
                row.get(field)
                for field in fields
                if row.get(field) is not None
                and str(row.get(field)).strip()
            ),
            ""
        )
        text = str(value).strip()
        try:
            return f"{float(text.replace('$', '').replace(',', '')):g}"
        except ValueError:
            return re.sub(r"\s+", "", text).upper()

    def invoice_row_key(row):
        return (
            re.sub(r"\D", "", str(row.get("NDC/UPC", ""))),
            str(row.get("LOT#", "")).strip().upper(),
            re.sub(r"\D", "", str(row.get("EXP.DATE", ""))),
            normalized_row_value(row, "QTY"),
            normalized_row_value(row, "PARTIAL"),
            normalized_row_value(row, "UNIT COST", "UNIT_PRICE"),
            normalized_row_value(
                row,
                "EXTENDED COST",
                "EXTENDED_PRICE"
            )
        )

    existing_row_counts = {}
    for row in rows:
        row_key = invoice_row_key(row)
        existing_row_counts[row_key] = (
            existing_row_counts.get(row_key, 0) + 1
        )
    text_row_counts = {}
    for text_row in text_rows:
        text_row_key = invoice_row_key(text_row)
        text_row_counts[text_row_key] = (
            text_row_counts.get(text_row_key, 0) + 1
        )
        if (
            text_row_counts[text_row_key]
            > existing_row_counts.get(text_row_key, 0)
        ):
            rows.append(text_row)

    print(
        "[PDF DEBUG] MHB return-goods invoice rows returned: "
        f"{len(rows)}"
    )
    return rows

def parse_composite_packing_list(pdf_path):
    def normalized(value):
        return re.sub(r"[^A-Z0-9]", "", value.upper())

    def group_words_by_line(words):
        lines = []
        for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
            line = next(
                (
                    candidate for candidate in lines
                    if abs(candidate[0]["top"] - word["top"]) <= 3
                ),
                None
            )
            if line is None:
                lines.append([word])
            else:
                line.append(word)
        for line in lines:
            line.sort(key=lambda item: item["x0"])
        return lines

    def find_header(lines, aliases):
        targets = {normalized(alias) for alias in aliases}
        for line in lines:
            for start in range(len(line)):
                combined = ""
                previous = None
                for end in range(start, len(line)):
                    current = line[end]
                    if (
                        previous is not None
                        and current["x0"] - previous["x1"] > 30
                    ):
                        break
                    combined += normalized(current["text"])
                    if combined in targets:
                        return {
                            "x0": line[start]["x0"],
                            "x1": current["x1"],
                            "top": line[start]["top"]
                        }
                    if not any(target.startswith(combined) for target in targets):
                        break
                    previous = current
        return None

    expiry_pattern = re.compile(
        r"(?<!\d)(?:0?[1-9]|1[0-2])/(?:\d{2}|\d{4})(?![/\d])"
    )
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        page_data = []
        is_composite = False
        for page in pdf.pages:
            text = extract_page_text(page) or ""
            is_composite = is_composite or bool(
                re.search(r"\bCOMPOSITE\s+PACKING\s+LIST\b", text, re.I)
            )
            page_data.append((page, text))
        if not is_composite:
            return rows

        page_layouts = []
        for page, _ in page_data:
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            lines = group_words_by_line(words)
            ndc_lines = []
            for line in lines:
                for word in line:
                    digits = re.sub(r"\D", "", word["text"])
                    if len(digits) not in {10, 11}:
                        continue
                    before_ndc = " ".join(
                        candidate["text"]
                        for candidate in line
                        if candidate["x1"] <= word["x0"]
                    )
                    if re.search(r"\bNDC\b", before_ndc, re.I):
                        ndc_lines.append((line, word, digits))
                        break
            page_layouts.append((lines, ndc_lines))

        for page_index, (lines, ndc_lines) in enumerate(page_layouts):
            for item_index, (item_line, ndc_word, ndc) in enumerate(ndc_lines):
                item_top = min(word["top"] for word in item_line)
                next_item_top = (
                    min(word["top"] for word in ndc_lines[item_index + 1][0])
                    if item_index + 1 < len(ndc_lines)
                    else float("inf")
                )
                block_lines = [
                    line for line in lines
                    if item_top <= min(word["top"] for word in line)
                    < next_item_top
                ]
                if (
                    item_index == len(ndc_lines) - 1
                    and page_index + 1 < len(page_layouts)
                ):
                    page_bottom = max(
                        (
                            word["top"]
                            for line in lines
                            for word in line
                        ),
                        default=item_top
                    )
                    for following_lines, following_ndc_lines in (
                        page_layouts[page_index + 1:]
                    ):
                        next_page_item_top = (
                            min(
                                word["top"]
                                for word in following_ndc_lines[0][0]
                            )
                            if following_ndc_lines
                            else float("inf")
                        )
                        continuation_lines = []
                        for line in following_lines:
                            line_top = min(word["top"] for word in line)
                            if line_top >= next_page_item_top:
                                continue
                            line_text = " ".join(
                                word["text"] for word in line
                            )
                            if (
                                expiry_pattern.search(line_text)
                                or re.search(
                                    r"(?:Average\s+Unit\s+Cost|"
                                    r"Total\s+NDC\s+Value)",
                                    line_text,
                                    re.I
                                )
                            ):
                                shift = (
                                    page_bottom + 5
                                    - min(word["top"] for word in line)
                                )
                                continuation_lines.append([
                                    dict(word, top=word["top"] + shift)
                                    for word in line
                                ])
                        block_lines.extend(continuation_lines)
                        if continuation_lines:
                            page_bottom = max(
                                word["top"]
                                for line in continuation_lines
                                for word in line
                            )
                        if following_ndc_lines:
                            break

                package_header = find_header(
                    [item_line],
                    ("PKG SIZE", "PACKAGE SIZE", "PACK SIZE")
                )
                description_end = (
                    package_header["x0"]
                    if package_header
                    else min(
                        (
                            header["x0"]
                            for header in (
                                find_header([item_line], ("CASE SIZE",)),
                                find_header([item_line], ("DEA CLASS",))
                            )
                            if header
                        ),
                        default=float("inf")
                    )
                )
                description = " ".join(
                    word["text"]
                    for word in item_line
                    if word["x0"] >= ndc_word["x1"]
                    and word["x0"] < description_end
                ).strip()
                if not description:
                    continue

                package_size = ""
                if package_header:
                    package_size = next(
                        (
                            match.group(0)
                            for word in item_line
                            if word["x0"] >= package_header["x1"]
                            for match in [
                                re.search(r"\d+(?:\.\d+)?", word["text"])
                            ]
                            if match
                        ),
                        ""
                    )

                table_lines = [
                    line for line in block_lines
                    if min(word["top"] for word in line) > item_top
                ]
                aliases = {
                    "lot": ("LOT NUMBER", "LOT NO", "LOT"),
                    "expiry": ("EXP DATE", "EXPIRY DATE", "EXPIRATION DATE", "EXP"),
                    "full": ("FULL QTY", "FULL QUANTITY", "FULL"),
                    "partial": ("PARTIAL QTY", "PARTIAL QUANTITY", "PARTIAL")
                }
                headers = {
                    field: find_header(table_lines, field_aliases)
                    for field, field_aliases in aliases.items()
                }
                if any(headers[field] is None for field in aliases):
                    continue

                ordered_headers = sorted(
                    (header["x0"], field)
                    for field, header in headers.items()
                )
                bounds = {}
                for index, (left, field) in enumerate(ordered_headers):
                    previous_left = (
                        ordered_headers[index - 1][0]
                        if index
                        else float("-inf")
                    )
                    next_left = (
                        ordered_headers[index + 1][0]
                        if index + 1 < len(ordered_headers)
                        else float("inf")
                    )
                    bounds[field] = (
                        (previous_left + left) / 2,
                        (left + next_left) / 2
                    )

                header_bottom = max(
                    headers[field]["top"] for field in headers
                )
                lot_details = []
                for line in table_lines:
                    line_top = min(word["top"] for word in line)
                    if line_top <= header_bottom:
                        continue
                    line_text = " ".join(word["text"] for word in line)
                    expiry_match = expiry_pattern.search(line_text)
                    if not expiry_match:
                        continue

                    expiry_word = next(
                        (
                            word for word in line
                            if expiry_match.group(0) in word["text"]
                        ),
                        None
                    )
                    if not expiry_word:
                        continue

                    def column_text(field):
                        left, right = bounds[field]
                        return " ".join(
                            word["text"]
                            for word in line
                            if left
                            <= (word["x0"] + word["x1"]) / 2
                            < right
                        ).strip()

                    lot = column_text("lot")
                    if not lot:
                        lot = " ".join(
                            word["text"]
                            for word in line
                            if word["x1"] <= expiry_word["x0"]
                        ).strip()
                    lot = re.sub(r"[^A-Z0-9-]", "", lot.upper())
                    if not lot:
                        continue

                    full_match = re.search(
                        r"\d+(?:\.\d+)?", column_text("full")
                    )
                    partial_match = re.search(
                        r"\d+(?:\.\d+)?", column_text("partial")
                    )
                    full_quantity = full_match.group(0) if full_match else "0"
                    partial_quantity = (
                        partial_match.group(0) if partial_match else "0"
                    )
                    expiry_value = expiry_match.group(0)
                    expiry_format = (
                        "%m/%y"
                        if len(expiry_value.split("/")[-1]) == 2
                        else "%m/%Y"
                    )
                    expiry_date = pd.to_datetime(
                        expiry_value,
                        format=expiry_format,
                        errors="coerce"
                    )
                    if not pd.isna(expiry_date):
                        expiry_value = (
                            expiry_date + pd.offsets.MonthEnd(0)
                        ).strftime("%m/%d/%Y")
                    lot_details.append({
                        "lot": lot,
                        "expiry": expiry_value,
                        "full": full_quantity,
                        "partial": partial_quantity
                    })

                if not lot_details:
                    continue

                block_text = "\n".join(
                    " ".join(word["text"] for word in line)
                    for line in block_lines
                )
                unit_cost_match = re.search(
                    r"Average\s+Unit\s+Cost\s*:?\s*\$?\s*"
                    r"([\d,]+\.\d{2})",
                    block_text,
                    re.I
                )
                total_value_match = re.search(
                    r"Total\s+NDC\s+Value\s*:?\s*\$?\s*"
                    r"([\d,]+\.\d{2})",
                    block_text,
                    re.I
                )
                unit_cost = (
                    unit_cost_match.group(1).replace(",", "")
                    if unit_cost_match
                    else ""
                )
                total_value = (
                    total_value_match.group(1).replace(",", "")
                    if total_value_match
                    else ""
                )
                quantities = [
                    Decimal(detail["full"]) + Decimal(detail["partial"])
                    for detail in lot_details
                ]
                total_quantity = sum(quantities, Decimal("0"))
                if total_value and total_quantity > 0:
                    total_amount = Decimal(total_value)
                    remaining_amount = total_amount
                    extended_costs = []
                    for index, quantity in enumerate(quantities):
                        if index == len(quantities) - 1:
                            extended_amount = remaining_amount
                        else:
                            extended_amount = (
                                total_amount * quantity / total_quantity
                            ).quantize(
                                Decimal("0.01"),
                                rounding=ROUND_HALF_UP
                            )
                            remaining_amount -= extended_amount
                        extended_costs.append(float(extended_amount))
                else:
                    extended_costs = [
                        multiply_money(unit_cost, quantity)
                        if unit_cost
                        else ""
                        for quantity in quantities
                    ]

                for detail, quantity, extended_cost in zip(
                    lot_details,
                    quantities,
                    extended_costs
                ):
                    rows.append({
                        "NDC/UPC": ndc,
                        "NDC PREFIX": "",
                        "DESCRIPTION": description,
                        "SIZE/DSG": package_size,
                        "LOT#": detail["lot"],
                        "EXP.DATE": detail["expiry"],
                        "F/P/E": "F",
                        "QTY": detail["full"],
                        "PARTIAL": detail["partial"],
                        "UNIT COST": unit_cost,
                        "EXTENDED COST": extended_cost,
                        "Quantity": "",
                        "Concatenate": ""
                    })

    print(
        f"[PDF DEBUG] Composite packing-list rows returned: {len(rows)}"
    )
    return rows


def parse_header_driven_pdf(pdf_path):
    header_aliases = {
        "description": (
            "product name",
            "product",
            "description",
            "drug name",
            "item description"
        ),
        "ndc": ("ndc", "ndc/upc", "ndc number", "product ndc"),
        "lot": ("lot", "lot number", "lot no", "batch", "batch number"),
        "expiry": (
            "exp date",
            "exp",
            "expiry date",
            "expiration date",
            "expiration",
            "expiry"
        ),
        "pack_size": (
            "pack size",
            "pkg size",
            "package size",
            "pkg",
            "size"
        ),
        "full": ("full", "full qty", "full quantity", "quantity", "qty"),
        "partial": ("partial", "partial qty", "partial quantity"),
        "price": (
            "price",
            "wac price",
            "unit price",
            "unit cost",
            "cost"
        ),
        "value": (
            "value",
            "est value",
            "extended value",
            "extended cost",
            "ext cost",
            "total",
            "amt",
            "amount"
        )
    }

    def normalized_header(value):
        return re.sub(r"[^A-Z0-9]", "", value.upper())

    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            ndc_candidates = [
                word for word in words
                if len(re.sub(r"\D", "", word["text"])) in {10, 11}
            ]
            if not ndc_candidates:
                continue

            first_ndc_top = min(word["top"] for word in ndc_candidates)
            header_lines = []
            for word in sorted(
                words,
                key=lambda item: (item["top"], item["x0"])
            ):
                line = next(
                    (
                        candidate for candidate in header_lines
                        if abs(candidate[0]["top"] - word["top"]) <= 3
                    ),
                    None
                )
                if line is None:
                    header_lines.append([word])
                else:
                    line.append(word)

            header_candidates = []
            for line in header_lines:
                line_top = min(word["top"] for word in line)
                if not first_ndc_top - 55 <= line_top < first_ndc_top:
                    continue
                line.sort(key=lambda item: item["x0"])
                line_headers = {}
                for field, aliases in header_aliases.items():
                    normalized_aliases = {
                        normalized_header(alias) for alias in aliases
                    }
                    for start in range(len(line)):
                        combined = ""
                        previous = None
                        for end in range(start, len(line)):
                            current = line[end]
                            if (
                                previous is not None
                                and current["x0"] - previous["x1"] > 30
                            ):
                                break
                            combined += normalized_header(current["text"])
                            if combined in normalized_aliases:
                                line_headers[field] = {
                                    "x0": line[start]["x0"],
                                    "x1": current["x1"],
                                    "top": line[start]["top"]
                                }
                                break
                            if not any(
                                alias.startswith(combined)
                                for alias in normalized_aliases
                            ):
                                break
                            previous = current
                        if field in line_headers:
                            break
                if line_headers:
                    header_candidates.append((line_top, line_headers))

            required = {"description", "ndc", "lot", "expiry"}
            best_headers = {}
            if header_candidates:
                for base_top, base_headers in header_candidates:
                    merged_headers = dict(base_headers)
                    for candidate_top, candidate_headers in header_candidates:
                        if abs(candidate_top - base_top) > 45:
                            continue
                        for field, header in candidate_headers.items():
                            if field not in merged_headers:
                                merged_headers[field] = header
                    if (
                        len(required.intersection(merged_headers))
                        > len(required.intersection(best_headers))
                        or (
                            len(required.intersection(merged_headers))
                            == len(required.intersection(best_headers))
                            and len(merged_headers) > len(best_headers)
                        )
                    ):
                        best_headers = merged_headers

            if not required.issubset(best_headers):
                continue

            ordered_headers = sorted(
                (
                    (header["x0"], field)
                    for field, header in best_headers.items()
                )
            )
            column_bounds = {}
            for index, (left, field) in enumerate(ordered_headers):
                right = (
                    ordered_headers[index + 1][0] - 5
                    if index + 1 < len(ordered_headers)
                    else float("inf")
                )
                column_bounds[field] = (left - 5, right)

            ndc_left, ndc_right = column_bounds["ndc"]
            item_ndc_candidates = [
                word for word in ndc_candidates
                if word["top"] > best_headers["ndc"]["top"]
                and ndc_left
                <= (word["x0"] + word["x1"]) / 2
                < ndc_right
            ]

            def words_in_column(row_words, field):
                if field not in column_bounds:
                    return []
                left, right = column_bounds[field]
                return sorted(
                    (
                        word for word in row_words
                        if left <= (word["x0"] + word["x1"]) / 2 < right
                    ),
                    key=lambda item: item["x0"]
                )

            seen_row_tops = []
            for ndc_word in item_ndc_candidates:
                row_top = ndc_word["top"]
                if any(abs(row_top - seen_top) <= 2.5 for seen_top in seen_row_tops):
                    continue
                row_words = [
                    word for word in words
                    if abs(word["top"] - row_top) <= 2.5
                ]
                ndc_text = "".join(
                    word["text"]
                    for word in words_in_column(row_words, "ndc")
                )
                ndc_digits = re.sub(r"\D", "", ndc_text)
                ndc_match = re.search(r"\d{11}|\d{10}", ndc_digits)
                if not ndc_match:
                    continue

                def column_text(field):
                    return " ".join(
                        word["text"]
                        for word in words_in_column(row_words, field)
                    ).strip()

                description = column_text("description")
                lot = column_text("lot")
                expiry_text = column_text("expiry")
                expiry_match = re.search(
                    r"\d{1,2}/\d{1,2}/\d{2,4}|\d{1,2}/\d{2,4}",
                    expiry_text
                )
                if not description or not lot or not expiry_match:
                    continue
                expiry_value = expiry_match.group(0)
                if re.fullmatch(r"\d{1,2}/\d{2,4}", expiry_value):
                    month_year_format = (
                        "%m/%y"
                        if len(expiry_value.split("/")[-1]) == 2
                        else "%m/%Y"
                    )
                    expiry_date = pd.to_datetime(
                        expiry_value,
                        format=month_year_format,
                        errors="coerce"
                    )
                    if not pd.isna(expiry_date):
                        expiry_value = (
                            expiry_date + pd.offsets.MonthEnd(0)
                        ).strftime("%m/%d/%Y")

                def numeric_value(field):
                    if field not in best_headers:
                        return ""
                    match = re.search(
                        r"\d+(?:\.\d+)?",
                        column_text(field)
                    )
                    return match.group(0) if match else ""

                def money_value(field):
                    if field not in best_headers:
                        return ""
                    match = re.search(
                        r"\$?\s*([\d,]+(?:\.\d{2})?)",
                        column_text(field)
                    )
                    return match.group(1).replace(",", "") if match else ""

                full_quantity = numeric_value("full")
                partial_text = column_text("partial")
                partial_numeric = re.fullmatch(
                    r"\d+(?:\.\d+)?%?",
                    partial_text
                )
                partial_quantity = (
                    partial_numeric.group(0)
                    if partial_numeric
                    else partial_text
                )
                unit_cost = money_value("price")
                extended_cost = money_value("value")
                if not extended_cost and unit_cost and full_quantity:
                    extended_cost = multiply_money(
                        unit_cost,
                        full_quantity
                    )
                rows.append({
                    "NDC/UPC": ndc_match.group(0),
                    "NDC PREFIX": "",
                    "DESCRIPTION": description,
                    "SIZE/DSG": numeric_value("pack_size"),
                    "LOT#": lot,
                    "EXP.DATE": expiry_value,
                    "F/P/E": (
                        "F" if "full" in best_headers
                        else "P" if "partial" in best_headers
                        else ""
                    ),
                    "QTY": full_quantity,
                    "PARTIAL": partial_quantity,
                    "UNIT COST": unit_cost,
                    "EXTENDED COST": extended_cost,
                    "Quantity": "",
                    "Concatenate": ""
                })
                seen_row_tops.append(row_top)

    print(
        f"[PDF DEBUG] Header-driven fallback rows returned: {len(rows)}"
    )
    return rows

fallback_export_state = None

def save_extraction_fallback():
    if not fallback_export_state:
        return

    fallback_rows = fallback_export_state["rows"]
    fallback_frame = (
        pd.DataFrame(fallback_rows)
        if fallback_rows
        else pd.DataFrame({
            "Extracted PDF Text": fallback_export_state["lines"]
        })
    )
    fallback_path = fallback_export_state["excel_path"]
    try:
        fallback_frame.to_excel(
            fallback_path,
            index=False,
            startrow=1
        )
    except PermissionError:
        fallback_path = os.path.join(
            EXCEL_DIR,
            f"{fallback_export_state['pdf_name']}- Processed File_"
            f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_fallback.xlsx"
        )
        try:
            fallback_frame.to_excel(
                fallback_path,
                index=False,
                startrow=1
            )
        except Exception as error:
            print(
                "Fallback Excel export failed for "
                f"{fallback_export_state['pdf_name']}: {error}"
            )
            return
    except Exception as error:
        print(
            "Fallback Excel export failed for "
            f"{fallback_export_state['pdf_name']}: {error}"
        )
        return

    try:
        fallback_workbook = load_workbook(fallback_path)
        fallback_sheet = fallback_workbook.active
        fallback_sheet["A1"] = fallback_export_state["pdf_name"]
        fallback_sheet["B1"] = fallback_export_state["customer_name"]
        fallback_sheet["C1"] = fallback_export_state["invoice_date"]
        fallback_sheet["D1"] = (
            f"Remit To: {fallback_export_state['remit_to']}"
        ).strip()
        fallback_workbook.save(fallback_path)
        print(
            "Normal workbook conversion did not finish; saved extracted "
            f"PDF data to fallback workbook: {fallback_path}"
        )
    except Exception as error:
        print(
            "Fallback Excel metadata could not be added to "
            f"{fallback_path}: {error}"
        )

atexit.register(save_extraction_fallback)

def extract_customer_name(text):
    original_name = str(text or "").strip()
    normalized_name = original_name.upper()
    if (
        "CENCORA" in normalized_name
        or "AMERISOURCEBERGEN" in normalized_name
        or "AMERISOURCE" in normalized_name
    ):
        return "CENCORA"
    elif "MCKESSON" in normalized_name:
        return "MCKESSON"
    elif "CARDINAL" in normalized_name:
        return "CARDINAL"    
    return original_name
# DETECT CUSTOMER
def detect_customer(remit_to):
    rt = str(remit_to).lower()
    for customer, config in CUSTOMER_CONFIG.items():
        for keyword in config["keywords"]:
            if keyword in rt:
                return customer
    return "GENERAL"
# PHARMALINK (UNCHANGED)
PRICE_AMOUNT_PATTERN = r"(?:\d{1,3}(?:,\d{3})+|\d*)\.\d+"
PL2_ROW_END = re.compile(
    rf"\${PRICE_AMOUNT_PATTERN}\s+\${PRICE_AMOUNT_PATTERN}$"
)
NDC_IDENTIFIER = (
    r"(?:\d{10,11}|\d{5}-\d{3}-\d{2}|"
    r"(?=[A-Z0-9]{10,13}(?![A-Z0-9]))"
    r"(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)[A-Z0-9]+)"
)
PL2_ROW_PATTERN = re.compile(
    rf"^\s*(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])\s*"
    r"(?P<body>.*?)\s+"
    rf"\$(?P<unit>{PRICE_AMOUNT_PATTERN})\s+"
    rf"\$(?P<extended>{PRICE_AMOUNT_PATTERN})$",
    re.S | re.IGNORECASE
)

_INMAR_ROW_PAT = re.compile(
    r"(?:(?P<prefix>[A-Z]{2})\s+)?"
    r"(?P<ndc>\d{10,11})\s+"
    r"(?P<desc>.*?)\s+"
    r"(?P<lot>[A-Z0-9]{3,})\s+"
    r"(?P<exp>\d{2}/\d{2}/\d{4})\s+"
    r"(?P<fpe>[A-Z])\s+"
    r"(?P<qty>\d+\.\d+)\s+"
    rf"(?P<unit>{PRICE_AMOUNT_PATTERN})\s+"
    rf"(?P<extended>(?:\d{{1,3}}(?:,\d{{3}})+|\d+)(?:\.\d+)?)$",
    re.S
)


def _pharmalink_descriptions_from_columns(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    ordered_headers = sorted(words, key=lambda word: (word["top"], word["x0"]))
    description_headers = [
        word for word in ordered_headers
        if re.sub(r"[^a-z]", "", word["text"].casefold())
        in {"description", "productname"}
    ]
    product_headers = [
        word for word in ordered_headers
        if word["text"].casefold().strip() == "product"
    ]
    name_headers = [
        word for word in ordered_headers
        if word["text"].casefold().strip() == "name"
    ]
    for product_header in product_headers:
        if any(
            abs(product_header["top"] - name_header["top"]) <= 4
            and name_header["x0"] >= product_header["x1"] - 2
            and name_header["x0"] - product_header["x1"] <= 30
            for name_header in name_headers
        ):
            description_headers.append(product_header)
    description_header = min(
        description_headers,
        key=lambda word: (word["top"], word["x0"]),
        default=None
    )
    control_header = next(
        (word for word in words if word["text"].casefold() == "ctrl"),
        None
    )
    expiry_header = next(
        (word for word in words if word["text"].casefold() == "exp"),
        None
    )
    if not description_header or not control_header or not expiry_header:
        return []

    expiry_words = sorted(
        {
            round(word["top"], 2)
            for word in words
            if expiry_header["x0"] - 12 <= word["x0"] <= expiry_header["x1"] + 20
            and re.fullmatch(r"\d{1,2}/\d{4}", word["text"])
        }
    )
    ordered_words = sorted(words, key=lambda word: (word["top"], word["x0"]))
    descriptions = []
    for index, top in enumerate(expiry_words):
        next_top = (
            expiry_words[index + 1]
            if index + 1 < len(expiry_words)
            else top + 10
        )
        description_end = min(next_top - 1, top + 10)
        description_words = [
            word["text"]
            for word in ordered_words
            if description_header["x0"] - 4 <= word["x0"] < control_header["x0"] - 2
            and top - 1 <= word["top"] < description_end
        ]
        descriptions.append(" ".join(description_words).strip())
    return descriptions


def parse_pharmalink_v2(pdf_path):
    rows, buffer = [], ""
    buffer_prefix = ""
    pending_prefix = ""
    pending_marker_details = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = extract_page_text(page)
            last_description_row_index = None
            can_append_description = False
            page_row_start = len(rows)

            if not text:
                print(
                    f"[PDF DEBUG] {os.path.basename(pdf_path)} "
                    f"page {page_number}: no extractable text"
                )
                continue

            print(
                f"\n[PDF DEBUG] Raw PharmaLink text "
                f"({os.path.basename(pdf_path)}, page {page_number}):"
            )
            print(text)

            for line in text.split("\n"):
                line = line.strip()

                if not line:
                    continue

                # Detect GA - or VA - even when NDC is on the same line
                marker_match = re.match(
                           r"^\s*([A-Za-z]+)\s*-\s*(.*)$",
                            line,
                            re.IGNORECASE
                        )
                line_prefix = ""

                if marker_match:
                    line_prefix = f"{marker_match.group(1).upper()} -"
                    line = marker_match.group(2).strip()

                    # Preserve the prefix for the next NDC row
                    pending_prefix = line_prefix
                    pending_marker_details = ""

                    # If marker has no remaining content, wait for NDC
                    if not line:
                        continue

                # A pending marker identifies the next token as the NDC,
                # including NDC identifiers containing letters.
                ndc_match = re.match(
                    rf"(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
                    line,
                    re.IGNORECASE
                ) if pending_prefix else None
                if ndc_match is None:
                    ndc_match = re.search(r"\b\d{10,11}\b", line)
                if ndc_match is None:
                    ndc_match = re.search(
                        rf"(?<![A-Z0-9]){NDC_IDENTIFIER}(?![A-Z0-9])",
                        line,
                        re.IGNORECASE
                    )

                if ndc_match:
                    # Finish the previous row first
                    if buffer:
                        print(
                            f"[PDF DEBUG] Finalizing prior buffer: {buffer}"
                        )
                        process_buffer(
                            buffer, rows, buffer_prefix
                        )

                    # Use prefix from current line or pending marker
                    buffer_prefix = line_prefix or pending_prefix
                    pending_prefix = ""

                    ndc = ndc_match.group(0)
                    ndc_tail = line[ndc_match.end():].strip()
                    if pending_marker_details:
                        detail_expiry = re.search(
                            r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
                            pending_marker_details
                        )
                        if detail_expiry and ndc_tail:
                            before_expiry = pending_marker_details[
                                :detail_expiry.start()
                            ].rstrip()
                            lot_separator = before_expiry.rfind(" ")
                            if lot_separator >= 0:
                                pending_marker_details = (
                                    before_expiry[:lot_separator]
                                    + " "
                                    + ndc_tail
                                    + before_expiry[lot_separator:]
                                    + " "
                                    + pending_marker_details[detail_expiry.start():]
                                )
                        buffer = f"{ndc} {pending_marker_details}".strip()
                        pending_marker_details = ""
                    else:
                        buffer = line[ndc_match.start():].strip()

                    print(
                        f"[PDF DEBUG] NDC found: {ndc_match.group(0)}; "
                        f"row buffer starts as: {buffer}; "
                        f"preserved prefix: {buffer_prefix!r}"
                    )

                else:
                    # Append continuation text to current row
                    if buffer:
                        buffer += " " + line
                        can_append_description = False
                    elif pending_prefix and line_prefix:
                        pending_marker_details = line
                        can_append_description = False
                    elif pending_marker_details:
                        pending_marker_details += " " + line
                        can_append_description = False
                    elif can_append_description and last_description_row_index is not None:
                        description_continuation = re.fullmatch(
                            r"[A-Z][A-Z0-9'/%-]*(?:\s+[A-Z][A-Z0-9'/%-]*)*",
                            line
                        )
                        if (
                            description_continuation
                            and not re.fullmatch(
                                r"(?:TOTAL|SUB[ -]?TOTAL|PAGE(?:\s+\d+)?)",
                                line,
                                re.IGNORECASE
                            )
                        ):
                            previous_description = rows[
                                last_description_row_index
                            ].get("DESCRIPTION", "").strip()
                            rows[last_description_row_index]["DESCRIPTION"] = (
                                f"{previous_description} {line}".strip()
                            )
                        else:
                            can_append_description = False
                    else:
                        can_append_description = False

                # Finalize a complete row
                if buffer and PL2_ROW_END.search(buffer):
                    print(
                        f"[PDF DEBUG] Price-ending row buffer: {buffer}"
                    )
                    rows_before_emit = len(rows)
                    process_buffer(
                        buffer, rows, buffer_prefix
                    )
                    if len(rows) > rows_before_emit:
                        last_description_row_index = len(rows) - 1
                        can_append_description = True
                    buffer = ""
                    buffer_prefix = ""

            if buffer:
                print(
                    f"[PDF DEBUG] Buffer remains at end of page "
                    f"{page_number}: {buffer}"
                )

            page_rows = rows[page_row_start:]
            column_descriptions = _pharmalink_descriptions_from_columns(page)
            if len(column_descriptions) == len(page_rows):
                for row, description in zip(page_rows, column_descriptions):
                    if description:
                        row["DESCRIPTION"] = description
            elif column_descriptions:
                print(
                    f"[PDF DEBUG] Could not align PharmaLink description "
                    f"columns on page {page_number}: found "
                    f"{len(column_descriptions)} description rows for "
                    f"{len(page_rows)} parsed rows"
                )

    if buffer:
        print(f"[PDF DEBUG] Processing final buffer: {buffer}")
        process_buffer(buffer, rows, buffer_prefix)

    print(f"[PDF DEBUG] PharmaLink rows returned: {len(rows)}")

    for row_number, row in enumerate(rows, start=1):
        print(
            f"[PDF DEBUG] Parsed PharmaLink row "
            f"{row_number}: {row}"
        )

    return rows

def process_buffer(buffer, rows, ndc_prefix=""):
    m = PL2_ROW_PATTERN.search(buffer)
    if not m:
        print(f"[PDF DEBUG] Buffer did not match row pattern: {buffer}")
        return
    body = m.group("body").strip()
    body = re.sub(r"\s+", " ", body)
    body = re.sub(r"-\s+", "-", body)

    expiry_match = re.search(
        r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
        body
    )
    if expiry_match:
        before_expiry = body[:expiry_match.start()].rstrip()
        lot_match = re.search(r"(\S+)$", before_expiry)
        if lot_match:
            description = before_expiry[:lot_match.start()].strip()
            lot = lot_match.group(1)
            exp = expiry_match.group(1)
            trailing_values = [
                token for token in body[expiry_match.end():].split()
                if re.fullmatch(r"\d+(?:\.\d+)?", token)
            ]
            pkg_size = trailing_values[0] if trailing_values else ""
            units_per_pkg = trailing_values[1] if len(trailing_values) > 1 else ""
            quantity_values = trailing_values[2:]
            qty = ""
            partial = ""

            if len(quantity_values) >= 2:
                qty, partial = quantity_values[-2:]
            elif quantity_values:
                value = quantity_values[0]
                try:
                    unit_price = float(m.group("unit").replace(",", ""))
                    extended_price = float(m.group("extended").replace(",", ""))
                    package_units = float(pkg_size)
                    if unit_price > 0 and package_units > 0:
                        extended_quantity = extended_price / unit_price
                        full_error = abs(extended_quantity - float(value))
                        partial_error = abs(
                            extended_quantity * package_units
                            - float(value)
                        )
                        if partial_error < full_error:
                            partial = value
                        else:
                            qty = value
                    else:
                        qty = value
                except (TypeError, ValueError, ZeroDivisionError):
                    qty = value

            rows.append({
                "NDC/UPC": m.group("ndc"),
                "NDC PREFIX": ndc_prefix,
                "DESCRIPTION": description,
                "SIZE/DSG": pkg_size,
                "LOT#": lot,
                "EXP.DATE": exp,
                "QTY": qty,
                "PARTIAL": partial,
                "UNIT_PRICE": m.group("unit").replace(",", ""),
                "EXTENDED_PRICE": m.group("extended").replace(",", "")
            })
            print(f"[PDF DEBUG] Row pattern matched and parsed: {rows[-1]}")
            return

    parts = body.split()
    qty = lot = exp = ""
    while parts:
        token = parts[-1]
        if re.fullmatch(r"\d+", token):
            qty = parts.pop()
        elif re.fullmatch(r"(?:\d{2}/\d{2}/\d{4}|\d{1,2}/\d{4})", token):
            exp = parts.pop()
        elif re.fullmatch(r"[A-Z0-9]{4,10}", token):
            lot = parts.pop()
        else:
            break
    description = " ".join(parts)
    rows.append({
        "NDC/UPC": m.group("ndc"),
        "NDC PREFIX": ndc_prefix,
        "DESCRIPTION": description,
        "LOT#": lot,
        "EXP.DATE": exp,
        "QTY": qty,
        "UNIT_PRICE": m.group("unit"),
        "EXTENDED_PRICE": m.group("extended")
    })
    print(f"[PDF DEBUG] Row pattern matched and parsed: {rows[-1]}")

def _packing_slip_try_emit(buffer, rows, ndc_prefix=""):
    buffer = re.sub(r"\s+", " ", buffer).strip()
    print(
        f"[PDF DEBUG] Packing-slip emit attempt; "
        f"prefix={ndc_prefix!r}; buffer={buffer}"
    )
    state_match = re.match(r"^([A-Z]{2})\s*-\s*", buffer)
    if state_match:
        buffer = buffer[state_match.end():].lstrip()
    ndc_match = re.match(
        rf"^({NDC_IDENTIFIER})(?![A-Z0-9])\s*(.+)$",
        buffer,
        re.I
    )
    currency_pattern = r"\$\s*([\d,]+)\s*\.\s*(\d{2})"
    price_matches = list(re.finditer(currency_pattern, buffer))
    if len(price_matches) < 2:
        price_matches = list(
            re.finditer(r"([\d,]+)\s*\.\s*(\d{2})", buffer)
        )
    expiry_match = re.search(
        r"(?<!\S)(\d{1,2}/\d{4}|\d{1,2}/\d{1,2}/\d{4})(?!\S)",
        buffer
    )
    if not ndc_match:
        print("[PDF DEBUG] Packing-slip buffer rejected: NDC not found")
        return
    if not expiry_match:
        print("[PDF DEBUG] Packing-slip buffer rejected: expiry not found")
        return

    def format_price(match):
        if match is None:
            return ""
        return f"{match.group(1).replace(',', '')}.{match.group(2)}"

    unit_price = format_price(price_matches[-2] if len(price_matches) >= 2 else None)
    extended_price = format_price(price_matches[-1] if len(price_matches) >= 2 else None)
    before_expiry = buffer[ndc_match.end():expiry_match.start()].strip()
    description_parts = before_expiry.split()
    if len(description_parts) < 2:
        print(
            "[PDF DEBUG] Packing-slip buffer rejected: description/lot "
            f"tokens missing before expiry: {before_expiry!r}"
        )
        return

    lot = description_parts.pop()
    description = " ".join(description_parts)
    trailing_end = (
        price_matches[0].start()
        if price_matches
        else len(buffer)
    )
    trailing = buffer[expiry_match.end():trailing_end].split()
    numeric_fields = [
        token for token in trailing
        if re.fullmatch(r"\d+", token)
    ]
    if len(numeric_fields) < 2:
        print(
            "[PDF DEBUG] Packing-slip buffer rejected: package/quantity "
            f"numbers missing after expiry: {trailing!r}"
        )
        return

    pkg_size, units_per_pkg = numeric_fields[:2]
    quantity_fields = numeric_fields[2:]
    full_qty = ""
    partial_qty = ""
    if len(quantity_fields) >= 2:
        full_qty, partial_qty = quantity_fields[-2:]
    elif quantity_fields:
        value = quantity_fields[0]
        try:
            unit_price_value = float(unit_price)
            extended_value = float(extended_price)
            package_size_value = float(pkg_size)
            extended_quantity = extended_value / unit_price_value
            full_error = abs(extended_quantity - float(value))
            partial_error = abs(
                extended_quantity * package_size_value
                - float(value)
            )
            if partial_error < full_error:
                partial_qty = value
            else:
                full_qty = value
        except (TypeError, ValueError, ZeroDivisionError):
            full_qty = value

    rows.append({
        "NDC/UPC": ndc_match.group(1),
        "NDC PREFIX": ndc_prefix,
        "DESCRIPTION": description,
        "SIZE/DSG": pkg_size,
        "LOT#": lot,
        "EXP.DATE": expiry_match.group(1),
        "F/P/E": "F",
        "QTY": full_qty,
        "PARTIAL": partial_qty,
        # The last two monetary values in the source row are Price and Est Value.
        "UNIT COST": unit_price,
        "EXTENDED COST": extended_price,
        "Quantity": "",
        "Concatenate": ""
    })
    print(f"[PDF DEBUG] Packing-slip row parsed: {rows[-1]}")

def _packing_slip_wrapped_marker_rows(words):
    lines = []
    for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
        if lines and abs(word["top"] - lines[-1]["top"]) <= 3:
            lines[-1]["words"].append(word)
        else:
            lines.append({"top": word["top"], "words": [word]})

    ndc_words = [
        word for word in words
        if re.fullmatch(r"\d{10,11}", word["text"])
    ]
    wrapped_rows = []
    for line in lines:
        line_words = sorted(line["words"], key=lambda item: item["x0"])
        for marker_index, marker_word in enumerate(line_words):
            marker_text = marker_word["text"].strip().upper()
            marker_text = marker_text.replace("–", "-").replace("—", "-")
            marker_match = re.fullmatch(r"(GA|VA)(?:\s*-)?", marker_text)
            if not marker_match:
                continue

            marker_indices = {marker_index}
            has_dash = marker_text.endswith("-")
            if (
                not has_dash
                and marker_index + 1 < len(line_words)
                and line_words[marker_index + 1]["text"].strip() in {"-", "–", "—"}
            ):
                marker_indices.add(marker_index + 1)
            elif not has_dash:
                continue

            marker_x = marker_word["x0"]
            marker_top = line["top"]
            nearby_ndcs = [
                word for word in ndc_words
                if 0 < word["top"] - marker_top <= 20
                and abs(word["x0"] - marker_x) <= 15
            ]
            if not nearby_ndcs:
                continue

            ndc_word = min(
                nearby_ndcs,
                key=lambda word: (
                    word["top"] - marker_top,
                    abs(word["x0"] - marker_x)
                )
            )
            row_details = [
                word["text"]
                for index, word in enumerate(line_words)
                if index not in marker_indices
            ]
            if not row_details:
                continue

            wrapped_rows.append((
                ndc_word["text"],
                f"{marker_match.group(1)} -",
                " ".join([ndc_word["text"], *row_details])
            ))
            break

    return wrapped_rows

def _packing_slip_rows_by_columns(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    ndc_words = [
        word for word in words
        if re.fullmatch(r"\d{10,11}", word["text"])
    ]
    if not ndc_words:
        return None

    first_item_top = min(word["top"] for word in ndc_words)
    header_words = [
        word for word in words
        if word["top"] < first_item_top
    ]
    header_lines = []
    for word in sorted(header_words, key=lambda item: (item["top"], item["x0"])):
        line = next(
            (
                candidate for candidate in header_lines
                if abs(candidate[0]["top"] - word["top"]) <= 3
            ),
            None
        )
        if line is None:
            header_lines.append([word])
        else:
            line.append(word)

    def find_header(*phrases):
        targets = {
            re.sub(r"[^A-Z0-9]", "", phrase.upper())
            for phrase in phrases
        }
        for line in header_lines:
            line.sort(key=lambda item: item["x0"])
            for start in range(len(line)):
                combined = ""
                previous = None
                for end in range(start, len(line)):
                    current = line[end]
                    if (
                        previous is not None
                        and current["x0"] - previous["x1"] > 30
                    ):
                        break
                    combined += re.sub(
                        r"[^A-Z0-9]", "", current["text"].upper()
                    )
                    if combined in targets:
                        return {
                            "x0": line[start]["x0"],
                            "x1": current["x1"],
                            "center": (
                                line[start]["x0"] + current["x1"]
                            ) / 2
                        }
                    if "UNITS" in targets and combined.startswith("UNITSIN"):
                        return {
                            "x0": line[start]["x0"],
                            "x1": current["x1"],
                            "center": (
                                line[start]["x0"] + current["x1"]
                            ) / 2
                        }
                    if not any(
                        target.startswith(combined)
                        for target in targets
                    ):
                        break
                    previous = current
        return None

    headers = {
        name: find_header(*labels)
        for name, labels in (
            ("product", ("Product Name", "Description")),
            ("ndc", ("NDC",)),
            ("expiry", ("Exp Date", "Exp", "Expiry")),
            ("lot", ("Lot Number", "Lot #", "Lot")),
            ("pack_size", ("Pack", "Pkg", "Pkg Size")),
            ("units_in_pkg", ("Units",)),
            ("full", ("Full",)),
            ("partial", ("Partial",)),
            ("price", ("Price",)),
            ("value", ("Value",))
        )
    }
    if any(headers[name] is None for name in ("product", "ndc", "expiry", "lot")):
        return None

    ordered_headers = sorted(
        (
            (header["x0"], name)
            for name, header in headers.items()
            if header is not None
        )
    )
    bounds = {}
    for index, (column_start, name) in enumerate(ordered_headers):
        left = column_start - 6
        right = (
            ordered_headers[index + 1][0] - 6
            if index + 1 < len(ordered_headers)
            else float("inf")
        )
        bounds[name] = (left, right)

    rows = []
    ndc_words.sort(key=lambda item: item["top"])
    for index, ndc_word in enumerate(ndc_words):
        row_top = ndc_word["top"]
        next_row_top = (
            ndc_words[index + 1]["top"]
            if index + 1 < len(ndc_words)
            else row_top + 24
        )
        row_bottom = min(
            next_row_top - 2.5,
            row_top + 24
        )
        row_words = [
            word for word in words
            if abs(word["top"] - row_top) <= 2.5
        ]

        def column_text(name):
            left, right = bounds[name]
            return " ".join(
                word["text"]
                for word in sorted(row_words, key=lambda item: item["x0"])
                if left <= (word["x0"] + word["x1"]) / 2 < right
            ).strip()

        product_left, product_right = bounds["product"]
        description_words = sorted(
            (
                word for word in words
                if product_left
                <= (word["x0"] + word["x1"]) / 2
                < product_right
                and row_top - 2.5
                <= word["top"]
                < row_bottom
            ),
            key=lambda item: (item["top"], item["x0"])
        )
        description = " ".join(
            word["text"] for word in description_words
        ).strip()
        lot = column_text("lot")
        expiry = column_text("expiry")
        expiry_match = re.search(
            r"\d{1,2}/\d{1,2}/\d{4}|\d{1,2}/\d{4}",
            expiry
        )
        if not description or not lot or not expiry_match:
            continue

        def numeric_value(name):
            if headers[name] is None:
                return ""
            match = re.search(r"\d+(?:\.\d+)?", column_text(name))
            return match.group(0) if match else ""

        def money_value(name):
            if headers[name] is None:
                return ""
            match = re.search(
                r"\$?\s*([\d,]+(?:\.\d{2})?)",
                column_text(name)
            )
            return match.group(1).replace(",", "") if match else ""

        partial_text = column_text("partial")
        partial_match = re.search(r"\d+(?:\.\d+)?%?", partial_text)
        unit_cost = money_value("price")
        if not unit_cost:
            partial_price_match = re.search(
                r"\$\s*([\d,]+\.\d{2})",
                partial_text
            )
            if partial_price_match:
                unit_cost = partial_price_match.group(1).replace(",", "")

        full_quantity = numeric_value("full")
        extended_cost = money_value("value")
        if not extended_cost and unit_cost and full_quantity:
            extended_cost = multiply_money(unit_cost, full_quantity)

        rows.append({
            "NDC/UPC": ndc_word["text"],
            "NDC PREFIX": "",
            "DESCRIPTION": description,
            "SIZE/DSG": numeric_value("pack_size"),
            "LOT#": lot,
            "EXP.DATE": expiry_match.group(0),
            "F/P/E": "F",
            "QTY": full_quantity,
            "PARTIAL": partial_match.group(0) if partial_match else "",
            "UNIT COST": unit_cost,
            "EXTENDED COST": extended_cost,
            "Quantity": "",
            "Concatenate": ""
        })
    return rows

def parse_return_form(pdf_path):
    rows = []
    month_pattern = (
        r"(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|"
        r"Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|"
        r"Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
    )
    ndc_pattern = re.compile(r"\d{5}-\d{3}-\d{2}|\d{10,11}")
    row_pattern = re.compile(
        r"^\s*\d+\s+"
        r"(?P<ndc>\d{5}-\d{3}-\d{2}|\d{10,11})\s+"
        r"(?P<description>.+?)\s+"
        r"(?P<lot>\S+)\s+"
        rf"(?P<expiry>{month_pattern}\s+\d{{4}}|\d{{1,2}}/\d{{2,4}})\s+"
        r"(?P<pkg_size>\S+)\s+"
        r"(?P<full_qty>\d+(?:\.\d+)?)\s+"
        r"(?:(?P<partial_qty>\S+)\s+)?"
        r"\$?(?P<cost>\d[\d,]*\.\d{2})\s+"
        r"\$?(?P<unit_cost>\d[\d,]*\.\d{2})\s+"
        r"\$?(?P<total>\d[\d,]*\.\d{2})\s*$",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=2, y_tolerance=3)
            item_ndc_words = [
                word for word in words
                if ndc_pattern.fullmatch(word["text"])
            ]
            if item_ndc_words:
                first_item_top = min(
                    word["top"] for word in item_ndc_words
                )
                header_words = [
                    word for word in words
                    if word["top"] < first_item_top
                ]

                def find_column_header(label):
                    matching_words = [
                        word for word in header_words
                        if word["text"].casefold() == label.casefold()
                    ]
                    return (
                        min(matching_words, key=lambda word: word["x0"])
                        if matching_words
                        else None
                    )

                column_headers = {
                    name: find_column_header(label)
                    for name, label in (
                        ("ndc", "NDC"),
                        ("description", "Description"),
                        ("lot", "Lot"),
                        ("expiry", "Expiration"),
                        ("pkg_size", "Pkg"),
                        ("full_qty", "Full"),
                        ("partial_qty", "Partial"),
                        ("cost", "Cost"),
                        ("unit_cost", "Unit"),
                        ("total", "Total")
                    )
                }
                required_columns = (
                    "ndc",
                    "description",
                    "lot",
                    "expiry",
                    "full_qty",
                    "partial_qty"
                )
                if all(column_headers[name] for name in required_columns):
                    ordered_columns = sorted(
                        (
                            (column_headers[name]["x0"], name)
                            for name in required_columns
                            + ("pkg_size", "cost", "unit_cost", "total")
                            if column_headers[name]
                        )
                    )
                    column_bounds = {
                        name: (
                            x0 - 5,
                            (
                                ordered_columns[index + 1][0] - 5
                                if index + 1 < len(ordered_columns)
                                else float("inf")
                            )
                        )
                        for index, (x0, name) in enumerate(ordered_columns)
                    }
                    item_ndc_words.sort(key=lambda word: word["top"])
                    page_rows = []
                    for index, ndc_word in enumerate(item_ndc_words):
                        row_top = ndc_word["top"]
                        next_top = (
                            item_ndc_words[index + 1]["top"]
                            if index + 1 < len(item_ndc_words)
                            else row_top + 30
                        )
                        row_words = [
                            word for word in words
                            if abs(word["top"] - row_top) <= 2.5
                        ]

                        def column_text(name):
                            left, right = column_bounds[name]
                            return " ".join(
                                word["text"]
                                for word in sorted(
                                    row_words,
                                    key=lambda word: word["x0"]
                                )
                                if left
                                <= (word["x0"] + word["x1"]) / 2
                                < right
                            ).strip()

                        description_left, description_right = (
                            column_bounds["description"]
                        )
                        description = " ".join(
                            word["text"]
                            for word in sorted(
                                (
                                    word for word in words
                                    if description_left
                                    <= (word["x0"] + word["x1"]) / 2
                                    < description_right
                                    and row_top - 2.5
                                    <= word["top"]
                                    < min(next_top - 2.5, row_top + 30)
                                ),
                                key=lambda word: (
                                    word["top"], word["x0"]
                                )
                            )
                        ).strip()

                        def column_number(name):
                            value = column_text(name)
                            match = re.search(
                                r"\d+(?:\.\d+)?",
                                value
                            )
                            return match.group(0) if match else ""

                        def column_money(name):
                            value = column_text(name)
                            match = re.search(
                                r"\$?\s*([\d,]+\.\d{2})",
                                value
                            )
                            return (
                                match.group(1).replace(",", "")
                                if match else ""
                            )

                        lot = column_text("lot")
                        expiry = column_text("expiry")
                        expiry_match = re.search(
                            rf"{month_pattern}\s+\d{{4}}|"
                            r"\d{1,2}/\d{2,4}",
                            expiry,
                            re.IGNORECASE
                        )
                        if not description or not lot or not expiry_match:
                            continue
                        full_qty = column_number("full_qty")
                        partial_text = column_text("partial_qty")
                        partial_numeric = re.fullmatch(
                            r"\d+(?:\.\d+)?%?",
                            partial_text
                        )
                        partial_qty = (
                            partial_numeric.group(0)
                            if partial_numeric
                            else partial_text
                        )
                        page_rows.append({
                            "NDC/UPC": ndc_word["text"],
                            "NDC PREFIX": "",
                            "DESCRIPTION": re.sub(
                                r"^[^\w]+", "", description
                            ),
                            "SIZE/DSG": column_text("pkg_size"),
                            "LOT#": lot,
                            "EXP.DATE": expiry_match.group(0),
                            "F/P/E": "",
                            "QTY": full_qty,
                            "PARTIAL": partial_qty,
                            "UNIT COST": column_money("unit_cost"),
                            "EXTENDED COST": column_money("total")
                            or column_money("cost")
                        })
                    if page_rows:
                        rows.extend(page_rows)
                        continue

            text = extract_page_text(page)
            if not text:
                continue
            for line in text.splitlines():
                match = row_pattern.match(line.strip())
                if not match:
                    continue
                description = re.sub(
                    r"^[^\w]+",
                    "",
                    match.group("description").strip()
                )
                rows.append({
                    "NDC/UPC": match.group("ndc"),
                    "NDC PREFIX": "",
                    "DESCRIPTION": description,
                    "SIZE/DSG": match.group("pkg_size"),
                    "LOT#": match.group("lot"),
                    "EXP.DATE": match.group("expiry"),
                    "F/P/E": "",
                    "QTY": match.group("full_qty"),
                    "PARTIAL": match.group("partial_qty") or "",
                    "UNIT COST": float(
                        match.group("unit_cost").replace(",", "")
                    ),
                    "EXTENDED COST": float(
                        match.group("total").replace(",", "")
                    )
                })
    print(f"[PDF DEBUG] Return-form rows returned: {len(rows)}")
    return rows

def extract_return_form_header(pdf_path):
    customer_name = ""
    invoice_date = ""
    month_pattern = (
        r"Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|"
        r"Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|"
        r"Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?"
    )
    date_pattern = re.compile(
        rf"^\s*(?P<month>{month_pattern})\s+"
        r"(?P<day>\d{1,2}),?\s+(?P<year>\d{4})\s*$",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        if not pdf.pages:
            return customer_name, invoice_date

        page = pdf.pages[0]
        text = extract_page_text(page) or ""
        for line in text.splitlines():
            date_match = date_pattern.match(line.strip())
            if date_match:
                parsed_date = pd.to_datetime(
                    " ".join(date_match.groupdict().values()),
                    format="%B %d %Y",
                    errors="coerce"
                )
                if pd.isna(parsed_date):
                    parsed_date = pd.to_datetime(
                        " ".join(date_match.groupdict().values()),
                        errors="coerce"
                    )
                if not pd.isna(parsed_date):
                    invoice_date = parsed_date.strftime("%m/%d/%Y")
                    break

        words = page.extract_words(x_tolerance=2, y_tolerance=3)
        header_lines = []
        for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
            matching_line = next(
                (
                    line for line in header_lines
                    if abs(line[0]["top"] - word["top"]) <= 2
                ),
                None
            )
            if matching_line is None:
                header_lines.append([word])
            else:
                matching_line.append(word)

        for line_index, line in enumerate(header_lines):
            line = sorted(line, key=lambda word: word["x0"])
            label_text = " ".join(word["text"] for word in line)
            if not re.search(
                r"\bIssue\s+Credit\s+to\s+Wholesaler\b",
                label_text,
                re.IGNORECASE
            ):
                continue

            label_left = min(
                word["x0"]
                for word in line
                if word["text"].casefold() == "issue"
            )
            for candidate_line in header_lines[line_index + 1:]:
                if candidate_line[0]["top"] <= max(
                    word["bottom"] for word in line
                ):
                    continue
                customer_words = sorted(
                    (
                        word for word in candidate_line
                        if label_left - 15 <= word["x0"] <= page.width
                    ),
                    key=lambda word: word["x0"]
                )
                if customer_words:
                    customer_name = " ".join(
                        word["text"] for word in customer_words
                    ).strip()
                break
            break

    return customer_name, invoice_date

def parse_return_goods_packing_list(pdf_path):
    rows = []
    row_pattern = re.compile(
        r"^\s*(?P<ndc>\d{10,11})\s+"
        r"(?P<description>.+?)\s+"
        r"(?P<qty>\d+(?:\.\d+)?)\s+"
        r"(?P<full>\d+)\s+"
        r"(?P<partial>\d+)\s+"
        r"(?P<pkg_size>\d+)\s+"
        r"(?P<case_size>\d+)\s+"
        r"(?P<lot>\S+)\s+"
        r"(?P<exp>\d{1,2}/\d{2,4})\s+"
        r"\$?(?P<value>\d[\d,]*\.\d{2})\s*$",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            if not text:
                continue
            for line in text.splitlines():
                match = row_pattern.match(line.strip())
                if not match:
                    continue
                value = float(match.group("value").replace(",", ""))
                quantity = float(match.group("qty"))
                expiry = match.group("exp")
                if re.fullmatch(r"\d{1,2}/\d{2}", expiry):
                    month, year = expiry.split("/")
                    expiry = f"{month}/20{year}"
                rows.append({
                    "NDC/UPC": match.group("ndc"),
                    "NDC PREFIX": "",
                    "DESCRIPTION": match.group("description").strip(),
                    "SIZE/DSG": match.group("pkg_size"),
                    "LOT#": match.group("lot"),
                    "EXP.DATE": expiry,
                    "F/P/E": "",
                    "QTY": match.group("qty"),
                    "PARTIAL": match.group("partial"),
                    "UNIT COST": (
                        round_money(value / quantity)
                        if quantity
                        else value
                    ),
                    "EXTENDED COST": value
                })
    print(
        f"[PDF DEBUG] Return-goods packing-list rows returned: {len(rows)}"
    )
    return rows

def parse_packing_slip(pdf_path):
    rows = []
    ndc_pattern = re.compile(
        rf"(?<![A-Z0-9])(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
        re.IGNORECASE
    )
    prefix_before_ndc_pattern = re.compile(
        r"(?:^|\s)(?P<prefix>GA|VA)\s*-\s*$",
        re.IGNORECASE
    )
    marker_ndc_pattern = re.compile(
        r"(?P<prefix>GA|VA)\s*-\s*"
        rf"(?P<ndc>{NDC_IDENTIFIER})(?![A-Z0-9])",
        re.IGNORECASE
    )
    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = extract_page_text(page)
            if not text:
                print(
                    f"[PDF DEBUG] Packing slip page {page_number}: "
                    "no extractable text"
                )
                continue
            print(
                f"\n[PDF DEBUG] Packing-slip parser input "
                f"({os.path.basename(pdf_path)}, page {page_number}):"
            )
            page_rows = []
            column_rows = _packing_slip_rows_by_columns(page)
            if column_rows:
                for row in column_rows:
                    print(
                        "[PDF DEBUG] Parsed column-based packing-slip row: "
                        f"{row}"
                    )
                page_rows.extend(column_rows)
            column_row_count = len(page_rows)
            text_rows = []
            wrapped_rows = _packing_slip_wrapped_marker_rows(
                page.extract_words(x_tolerance=2, y_tolerance=3)
            )
            rebuilt_rows = []
            for ndc_value, ndc_prefix, row_buffer in wrapped_rows:
                candidate_rows = []
                print(
                    f"[PDF DEBUG] Rebuilding wrapped {ndc_prefix} NDC "
                    f"{ndc_value} from its aligned detail row"
                )
                _packing_slip_try_emit(
                    row_buffer,
                    candidate_rows,
                    ndc_prefix
                )
                rebuilt_rows.extend(candidate_rows)

            paired_marker_text = re.sub(
                r"(?m)^[^\r\n]*?(?P<prefix>GA|VA)[ \t]*-[ \t]*"
                r"(?P<marker_tail>[^\r\n]*)\r?\n"
                r"[ \t]*(?P<ndc>\d{10,11})(?!\d)"
                r"(?P<ndc_tail>[^\r\n]*)",
                lambda match: " ".join(
                    part for part in (
                        f"{match.group('prefix').upper()} -",
                        match.group("ndc"),
                        match.group("marker_tail").strip(),
                        match.group("ndc_tail").strip()
                    ) if part
                ),
                text,
                flags=re.IGNORECASE
            )
            normalized_text = re.sub(
                r"\s+",
                " ",
                paired_marker_text
            ).strip()
            if paired_marker_text != text:
                print(
                    "[PDF DEBUG] Joined split marker/NDC line before "
                    f"matching on page {page_number}"
                )
            item_matches = list(ndc_pattern.finditer(normalized_text))
            marker_matches = list(
                marker_ndc_pattern.finditer(normalized_text)
            )
            marker_by_ndc_start = {
                match.start("ndc"): match
                for match in marker_matches
            }
            for marker_match in marker_matches:
                if not any(
                    match.start() == marker_match.start("ndc")
                    for match in item_matches
                ):
                    item_matches.append(marker_match)
            item_matches.sort(key=lambda match: (
                match.start("ndc")
                if "ndc" in match.re.groupindex
                else match.start()
            ))
            print(
                f"[PDF DEBUG] Found {len(item_matches)} NDC item boundaries "
                f"on page {page_number}"
            )
            for item_index, item_match in enumerate(item_matches):
                identifier_start = (
                    item_match.start("ndc")
                    if "ndc" in item_match.re.groupindex
                    else item_match.start()
                )
                ndc_value = (
                    item_match.group("ndc")
                    if "ndc" in item_match.re.groupindex
                    else item_match.group(0)
                )
                item_end = (
                    (
                        item_matches[item_index + 1].start("ndc")
                        if "ndc" in item_matches[item_index + 1].re.groupindex
                        else item_matches[item_index + 1].start()
                    )
                    if item_index + 1 < len(item_matches)
                    else len(normalized_text)
                )
                item_buffer = normalized_text[identifier_start:item_end].strip()
                summary_match = re.search(
                    r"\b(?:SUB[ -]?TOTAL|TOTAL\s+PRODUCTS|TOTAL)\b",
                    item_buffer,
                    re.IGNORECASE
                )
                if summary_match:
                    item_buffer = item_buffer[:summary_match.start()].strip()
                prefix_context = normalized_text[
                    max(0, identifier_start - 24):identifier_start
                ]
                prefix_match = prefix_before_ndc_pattern.search(
                    prefix_context
                )
                marker_match = marker_by_ndc_start.get(identifier_start)
                item_prefix = (
                    f"{marker_match.group('prefix').upper()} -"
                    if marker_match
                    else f"{prefix_match.group('prefix').upper()} -"
                    if prefix_match
                    else ""
                )
                print(
                    f"[PDF DEBUG] NDC {ndc_value} item segment; "
                    f"prefix={item_prefix!r}; buffer={item_buffer}"
                )
                _packing_slip_try_emit(
                    item_buffer,
                    text_rows,
                    item_prefix
                )

            def row_match_key(row):
                return (
                    re.sub(r"\D", "", str(row.get("NDC/UPC", ""))),
                    str(row.get("LOT#", "")).strip().upper(),
                    re.sub(r"\D", "", str(row.get("EXP.DATE", ""))),
                    re.sub(
                        r"[^0-9.]",
                        "",
                        str(row.get("UNIT COST", ""))
                    ),
                    re.sub(
                        r"[^0-9.]",
                        "",
                        str(row.get("EXTENDED COST", ""))
                    )
                )

            matched_column_rows = set()
            for text_row in text_rows:
                text_key = row_match_key(text_row)
                matching_index = next(
                    (
                        index for index, row in enumerate(page_rows)
                        if index < column_row_count
                        and index not in matched_column_rows
                        and row_match_key(row) == text_key
                    ),
                    None
                )
                if matching_index is None:
                    page_rows.append(text_row)
                    continue
                matched_column_rows.add(matching_index)
                matching_row = page_rows[matching_index]
                for field in ("QTY", "PARTIAL", "NDC PREFIX"):
                    if (
                        not str(matching_row.get(field, "")).strip()
                        and str(text_row.get(field, "")).strip()
                    ):
                        matching_row[field] = text_row[field]

            row_identity_fields = (
                "NDC/UPC",
                "SIZE/DSG",
                "LOT#",
                "EXP.DATE",
                "QTY",
                "PARTIAL",
                "UNIT COST",
                "EXTENDED COST"
            )
            for rebuilt_row in rebuilt_rows:
                identity = tuple(
                    rebuilt_row.get(field, "")
                    for field in row_identity_fields
                )
                matching_row = next(
                    (
                        row for row in page_rows
                        if tuple(
                            row.get(field, "")
                            for field in row_identity_fields
                        ) == identity
                    ),
                    None
                )
                if matching_row:
                    if not matching_row.get("NDC PREFIX"):
                        matching_row["NDC PREFIX"] = rebuilt_row["NDC PREFIX"]
                else:
                    page_rows.append(rebuilt_row)

            for row in page_rows:
                print(f"[PDF DEBUG] Parsed packing-slip row: {row}")
            rows.extend(page_rows)
    print(f"[PDF DEBUG] Packing-slip rows returned: {len(rows)}")
    return rows

_PHARMALOGISTICS_ROW_PATTERN = re.compile(
    r"^\s*(?P<ndc>\d{10,11})\s+"
    r"(?P<description>.+?)\s+"
    r"(?P<size>\S+)\s+"
    r"(?P<qty>\d+(?:\.\d+)?)\s+"
    r"(?P<ext_qty>\d+(?:\.\d+)?)\s+"
    r"(?P<dea>\S+)\s+"
    r"(?P<lot>\S+)\s+"
    r"(?P<exp>\d{1,2}/\d{1,2}/\d{4})\s+"
    r"\$?(?P<unit_price>\d[\d,]*(?:\.\d+)?)\s+"
    r"\$?(?P<extended_price>\d[\d,]*(?:\.\d+)?)\s+"
    r"(?P<line>\d+)\s*$",
    re.I
)

_PHARMALOGISTICS_IGNORED_LINE = re.compile(
    r"^(?:NDC\s*#?|PRODUCT\b|SIZE/?\s*DSG|QTY\b|EXT\s+QTY\b|"
    r"DEA\b|LOT\s*#?|EXP(?:IRATION)?\s*DATE|WAC\s+PRICE|"
    r"\$\s*AMT|LINE\b|PAGE\s+\d+|RETURN\s+GOODS|RETURN\s+TO\b|"
    r"DEBIT\s+DATE\b|ORIGINATING\s+CUSTOMER\b|WHOLESALER\b|"
    r"INDUSTRY\b|CONTACT\b|PHONE\b|TOTAL\b|"
    r"A\.\s*WHOLESALER ACQUISITION COST\b|"
    r"B\.\s*\*?\s*-\s*ITEM PURCHASED\b)",
    re.I
)

_PHARMALOGISTICS_FOOTER_START = re.compile(
    r"wholesaler\s+acquisition\s+cost|first\s+data\s+bank|"
    r"item\s+purchased\s+under\s+340\s*b|"
    r"please\s+forward\s+return\s+authorization|"
    r"manufacturer\s+may\s+agree\s+to\s+sell",
    re.I
)

def parse_pharmalogistics(pdf_path):
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            if not text:
                continue

            buffer = ""
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue
                if _PHARMALOGISTICS_FOOTER_START.search(line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                        buffer = ""
                    break
                if _PHARMALOGISTICS_IGNORED_LINE.search(line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                        buffer = ""
                    continue
                if re.match(r"^\d{10,11}\b", line):
                    if buffer:
                        _pharmalogistics_try_emit(buffer, rows)
                    buffer = line
                    parsed_row = _pharmalogistics_row(buffer)
                    if parsed_row:
                        rows.append(parsed_row)
                        buffer = ""
                elif buffer:
                    buffer = f"{buffer} {line}"
                    parsed_row = _pharmalogistics_row(buffer)
                    if parsed_row:
                        rows.append(parsed_row)
                        buffer = ""
            if buffer:
                _pharmalogistics_try_emit(buffer, rows)
    return rows

def _pharmalogistics_row(buffer):
    match = _PHARMALOGISTICS_ROW_PATTERN.match(
        re.sub(r"\s+", " ", buffer).strip()
    )
    if not match:
        return None

    description = match.group("description").strip()
    footer_match = _PHARMALOGISTICS_FOOTER_START.search(description)
    if footer_match:
        description = description[:footer_match.start()].rstrip()

    return {
        "NDC/UPC": match.group("ndc"),
        "DESCRIPTION": description,
        "SIZE/DSG": match.group("size"),
        "LOT#": match.group("lot"),
        "EXP.DATE": match.group("exp"),
        "F/P/E": "",
        "QTY": match.group("qty"),
        "PARTIAL": "",
        "UNIT COST": match.group("unit_price").replace(",", ""),
        "EXTENDED COST": match.group("extended_price").replace(",", ""),
        "LINE": match.group("line")
    }

def _pharmalogistics_try_emit(buffer, rows):
    parsed_row = _pharmalogistics_row(buffer)
    if parsed_row:
        rows.append(parsed_row)

# INMAR PARSER (UNCHANGED)
_INMAR_ROW_END = re.compile(r"\d+\.\d+\s+\d+\.\d+\s*$")

_INMAR_ROW_PAT = re.compile(
    r"(?:(?P<prefix>[A-Z]{2})\s+)?"
    r"(?P<ndc>\d{10,11})\s+"
    r"(?P<body>.+?)\s+"
    r"(?P<unit>\d+\.\d+)\s+"
    r"(?P<extended>\d*\.?\d+)\s*$"
)
_INMAR_SKIP = re.compile(r"(DESCRIPTION|INVOICE|TOTAL|SUB-TOTAL|====|----)", re.I)

def _inmar_smart_split(body):
    parts = body.split()
    desc_parts = []
    lot = exp = fpe = qty = ""
    # STEP 1: EXP (DATE)
    for i, p in enumerate(parts):
        if re.fullmatch(r"\d{2}/\d{2}/\d{4}", p):
            exp = p.replace("-", "/")
            parts.pop(i)
            break
    # STEP 2: F/P/E
    for i, p in enumerate(parts):
        if p in ["F", "P", "E"]:
            fpe = p
            parts.pop(i)
            break
    # STEP 3: LOT (ALPHANUM WITH DIGIT)
    for i in range(len(parts)-1, -1, -1):
        if re.fullmatch(r"[A-Z0-9]{4,}", parts[i]) and any(c.isdigit() for c in parts[i]):
            lot = parts[i]
            parts.pop(i)
            break
    # STEP 4: QTY (FLOAT)  FIX
    for i in range(len(parts)-1, -1, -1):
        if re.fullmatch(r"\d+\.\d+", parts[i]):
            qty = parts[i]
            parts.pop(i)
            break
    # FINAL DESCRIPTION
    desc = " ".join(parts)
    return desc, lot, exp, fpe, qty, ""

def parse_inmar(pdf_path):
    rows = []
    buffer = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            if not text:
                continue
            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue             
                if re.match(r"^(?:[A-Z]{2}\s+)?\d{10,11}", line):                          # Detect new row (WITH MS/NC support)                 
                    if buffer:                                                                 # Process previous buffer BEFORE overwriting
                        _inmar_try_emit(buffer, rows)
                    buffer = line
                elif _INMAR_SKIP.search(line):
                    continue
                else:                  
                    if buffer:                                                                # Continue multi-line row
                        buffer += " " + line           
            if buffer:                                                                           # flush ONLY at page end
                _inmar_try_emit(buffer, rows)
                buffer = ""
    return rows

def format_ndc(ndc):
    ndc = re.sub(r"\D", "", str(ndc))
    if len(ndc) == 10:
        return f"{ndc[:5]}-{ndc[5:8]}-{ndc[8:]}"
    ndc = ndc.zfill(11)
    labeler = ndc[:5]
    product = ndc[6:9]   # shift by 1 to get 3-digit product
    package = ndc[9:]
    return f"{labeler}-{product}-{package}"

def _inmar_try_emit(buffer, rows):   
    buffer = re.sub(r"(?<=\s)\.(\d+)", r"0.\1", buffer)                                          # Fix .25 → 0.25    
    buffer = re.split(r"Piece Processing Fee|THIS DOCUMENT IS A RETURN", buffer)[0]                 #  REMOVE FOOTER NOISE
    m = _INMAR_ROW_PAT.search(buffer)
    if not m:
     print(" FORCED PARSE:", buffer)  
    try:
        parts = buffer.split()   
        ndc = next((p for p in parts if re.match(r"\d{10,11}", p)), "")                                          # Extract NDC       
        numbers = [
            p.replace(",", "")
            for p in parts
            if re.fullmatch(PRICE_AMOUNT_PATTERN, p)
        ]
        
                                           # Extract numbers (unit & extended)
        unit = numbers[-2] if len(numbers) >= 2 else ""
        extended = numbers[-1] if len(numbers) >= 1 else ""      
        fpe = next((p for p in parts if p in ["F", "P", "E"]), "")                                # Extract F/P/E        
        prefix = ""                                                                                 # Extract PREFIX (GA, NC, etc.) 
        if re.fullmatch(r"[A-Z]{2}", parts[0]):
            prefix = parts[0]     
        # CORRECT QTY EXTRACTION (POSITION BASED)
        qty = ""
        partial = ""
        for i, p in enumerate(parts):
            if p in ["F", "P", "E"]:
                # next token after F/P/E is QTY
                if i + 1 < len(parts):
                    if re.fullmatch(r"\d+(\.\d+)?", parts[i + 1]):
                        qty = parts[i + 1]
                break
        if fpe == "P":
            partial = next(
                (p for p in parts if re.fullmatch(r"\d+%", p)),
                ""
            )
        # LOT EXTRACTION (FINAL FIX)
        lot = ""
        for i, p in enumerate(parts):            
            if re.fullmatch(r"\d{10,11}", p):                                           # Skip NDC (first numeric token)
                continue           
            if re.fullmatch(r"[A-Z0-9]{5,}", p) and any(c.isalpha() for c in p) and any(c.isdigit() for c in p):             # Match proper LOT pattern (like Z63W001, 1A3W001)
                lot = p
                break
        # Extract EXP
        exp_index = next(
            (
                i for i, p in enumerate(parts)
                if re.fullmatch(r"\d{2}[/-]\d{2}[/-]\d{4}", p)
            ),
            None
        )
        exp = parts[exp_index] if exp_index is not None else ""
        exp = exp.replace("-", "/") if exp else ""
        # DESCRIPTION EXTRACTION
        temp = re.sub(r"^[A-Z]{2}\s+", "", buffer)
        temp = re.sub(r"^\d{10,11}\s+", "", temp)
        temp = re.split(
            r"\s+[A-Z0-9]{5,}\s+\d{2}[/-]\d{2}[/-]\d{4}",
            temp
        )[0]
        desc_parts = temp.split()
        fpe_index = next(
            (
                i for i, token in enumerate(desc_parts)
                if token in {"F", "P", "E"}
            ),
            None
        )
        if fpe_index is not None:
            trailing_fields = desc_parts[:fpe_index]
            field_indices = []
            if exp_index is not None:
                field_indices.append(exp_index - (1 if prefix else 0) - 1)
            unknown_indices = [
                i for i, token in enumerate(trailing_fields)
                if token.casefold() == "unknown"
            ]
            if lot:
                lot_index = next(
                    (
                        i for i, token in enumerate(trailing_fields)
                        if token == lot
                    ),
                    None
                )
                if lot_index is not None:
                    field_indices.append(lot_index)
                unknown_after_lot = [
                    i for i in unknown_indices
                    if lot_index is not None and i > lot_index
                ]
                if unknown_after_lot and exp_index is None:
                    exp = trailing_fields[unknown_after_lot[-1]]
                    field_indices.append(unknown_after_lot[-1])
            elif unknown_indices:
                # A lone placeholder with no expiry date belongs to EXP.DATE;
                # otherwise placeholders fill LOT# then EXP.DATE.
                if exp_index is None and len(unknown_indices) == 1:
                    exp = trailing_fields[unknown_indices[0]]
                    field_indices.append(unknown_indices[0])
                else:
                    lot = trailing_fields[unknown_indices[0]]
                    field_indices.append(unknown_indices[0])
                if len(unknown_indices) > 1 and exp_index is None:
                    exp = trailing_fields[unknown_indices[-1]]
                    field_indices.append(unknown_indices[-1])
            if field_indices:
                desc_parts = desc_parts[:min(field_indices)]
            else:
                desc_parts = trailing_fields
        if exp_index is not None:
            # The expiry may appear after a lot token; only the description
            # before the first recognized trailing field belongs in this cell.
            exp_token_index = exp_index - (1 if prefix else 0) - 1
            if exp_token_index >= 0:
                desc_parts = desc_parts[:min(len(desc_parts), exp_token_index)]
        desc = " ".join(desc_parts).strip()
        rows.append({
           "State": prefix,
            "NDC/UPC": ndc if ndc else "",
            "DESCRIPTION": desc,
            "LOT#": lot,
            "EXP.DATE": exp,
            "F/P/E": fpe,
            "QTY": qty,   # FIXED (was missing)
            "PARTIAL": partial,
            "UNIT COST": unit,
            "EXTENDED COST": extended,
            "Quantity": "",
            "Concatenate": f"{format_ndc(ndc)}{lot}" if ndc else ""
        })
        return True
    except Exception as e:
        print("HARD FAIL:", buffer, e)
        return False
    
def calculate_sales_verification(df, source_df, qty_col_name):
    try:
        temp_df = source_df.copy()
        def normalize_key(val):
            return re.sub(r'[^A-Z0-9]', '', str(val).upper())
        temp_df["FINAL_KEY"] = (
            temp_df["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )     
        qty_col = None                                             # Detect qty column automatically
        for col in temp_df.columns:
            if "qty" in col.lower():
                qty_col = col
                break
        if not qty_col:
            print(f"No QTY column found for {qty_col_name}")
            df[qty_col_name] = ""
            return df
        temp_df[qty_col] = pd.to_numeric(temp_df[qty_col], errors="coerce").fillna(0)
        grouped = temp_df.groupby("FINAL_KEY", as_index=False)[qty_col].sum()
        data_map = dict(zip(grouped["FINAL_KEY"], grouped[qty_col]))      
        df[qty_col_name] = df["MATCH_KEY"].map(data_map).fillna(0)                                        # Apply mapping      
        df[qty_col_name] = df.groupby("Concatenate")[qty_col_name].transform(                             # Show only once per duplicate group
            lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
        )
        return df
    except Exception as e:
        print(f"{qty_col_name} failed:", e)
        df[qty_col_name] = ""
        return df    
        def normalize_key(val):
            return re.sub(
                r'[^A-Z0-9]',
                '',
                str(val).upper()
            )

        temp["FINAL_KEY"] = (
            temp["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )

        qty_col = next(
            (
                col
                for col in temp.columns
                if "qty" in col.lower()
            ),
            None
        )

        if not qty_col:
            print(f"QTY column missing for {customer_name}")
            return df

        temp[qty_col] = pd.to_numeric(
            temp[qty_col],
            errors="coerce"
        ).fillna(0)

        grouped = (
            temp.groupby("FINAL_KEY", as_index=False)[qty_col]
            .sum()
        )

        sales_map = dict(
            zip(grouped["FINAL_KEY"], grouped[qty_col])
        )

        df[sales_column] = (
            df["MATCH_KEY"]
            .map(sales_map)
            .fillna(0)
        )

        # SHOW ONLY ONCE
        df[sales_column] = (
            df.groupby("Concatenate")[sales_column]
            .transform(
                lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
            )
        )

        return df

    except Exception as e:

        print(f"{customer_name} validation failed:", e)

        return df
# DYNAMIC SUMMARY EXTRACTION
def extract_inmar_summary(pdf_path):
    summary_rows = []
    right_summary_rows = []
    summary_started = False
    captured_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = extract_page_text(page)
            if not text:
                continue
            lines = text.split("\n")
            for line in lines:
                clean_line = re.sub(
                    r"\s+",
                    " ",
                    line
                ).strip()
                line_lower = clean_line.casefold()
                is_processing_fee_line = bool(
                    re.search(
                        r"\b(?:case\s+)?processing\s+fee\b",
                        line_lower
                    )
                )
                is_case_processing_fee_line = bool(
                    re.search(
                        r"\bcase\s+processing\s+fee\s*@",
                        line_lower
                    )
                )
                # START SUMMARY
                if (
                    not summary_started
                    and (
                        "sub-total" in line_lower
                        or is_processing_fee_line
                        or is_case_processing_fee_line
                        or "piece processing fee" in line_lower
                        or "total due" in line_lower
                    )
                ):
                    summary_started = True
                # SKIP UNTIL SUMMARY STARTS
                if not summary_started:
                    continue
                # VALID SUMMARY LINE
                if (
                    (
                        "sub-total" in line_lower
                        or "total" in line_lower
                        or is_processing_fee_line
                        or is_case_processing_fee_line
                        or "piece processing fee" in line_lower
                    )
                    and
                    (
                        re.search(
                            r"\$(?:[\d,]+\.\d+|\.\d+)",
                            clean_line
                        )
                        or
                        re.search(
                            r"\s+\d+\s*$",
                            clean_line
                        )
                    )
                ):
                    captured_lines.append(clean_line)
                # STOP AFTER TOTAL DUE
                if "total due" in line_lower:
                    summary_started = False
                    break
    # BUILD SUMMARY ROWS
    for clean_line in captured_lines:
        amount = ""
        amount_matches = list(re.finditer(
            r"\$((?:[\d,]+\.\d+)|(?:\.\d+))",
            clean_line
        ))
        is_processing_fee_line = bool(
            re.search(
                r"\b(?:case\s+)?processing\s+fee\b",
                clean_line,
                flags=re.IGNORECASE
            )
        )
        amount_match = (
            amount_matches[-1]
            if is_processing_fee_line and amount_matches
            else amount_matches[0]
            if amount_matches
            else None
        )
        if amount_match:
            amount = amount_match.group(1)
        quantity = ""
        qty_match = re.search(
            r"(\d+)\s*$",
            clean_line
        )
        if qty_match:
            qty_value = qty_match.group(1)
            if not clean_line.endswith("." + qty_value):
                quantity = qty_value
        # CLEAN DESCRIPTION
        description = clean_line
        if is_processing_fee_line:
            description = re.sub(
                r"\$((?:[\d,]+\.\d+)|(?:\.\d+))",
                "",
                description
            )
        elif amount_match:
            description = description.replace(
                amount_match.group(0),
                ""
            )
        if quantity and description.endswith(quantity):
            description = description[:-len(quantity)]
        description = re.sub(
            r"\s+",
            " ",
            description
        ).strip()
        # LEFT SUMMARY
        summary_rows.append({
            "DESCRIPTION": description,
            "EXTENDED COST": (
                amount
                if amount
                else quantity
            )
        })
        # RIGHT SUMMARY
        right_summary_rows.append({
            "DESCRIPTION": description,
            "Quantity": quantity
        })

    return summary_rows, right_summary_rows

def extract_processed_for_name(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    for processed_word in words:
        if processed_word["text"].casefold() != "processed":
            continue

        ship_word = next(
            (
                word for word in words
                if word["text"].casefold() == "ship"
                and abs(word["top"] - processed_word["top"]) <= 2
            ),
            None
        )
        column_left = (
            (ship_word["x0"] + processed_word["x0"]) / 2
            if ship_word
            else processed_word["x0"] - 60
        )
        value_words = [
            word for word in words
            if word["x0"] >= column_left
            and processed_word["bottom"] < word["top"] <= processed_word["bottom"] + 35
        ]
        if not value_words:
            continue

        first_row_top = min(word["top"] for word in value_words)
        return " ".join(
            word["text"]
            for word in sorted(
                (
                    word for word in value_words
                    if abs(word["top"] - first_row_top) <= 2
                ),
                key=lambda word: word["x0"]
            )
        ).strip()
    return ""

def extract_returned_by_name(page):
    words = page.extract_words(x_tolerance=2, y_tolerance=3)
    word_lines = []
    for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
        line = next(
            (
                existing_line
                for existing_line in word_lines
                if abs(existing_line[0]["top"] - word["top"]) <= 2
            ),
            None
        )
        if line is None:
            word_lines.append([word])
        else:
            line.append(word)

    for line_index, line in enumerate(word_lines):
        line_text = " ".join(word["text"] for word in line)
        if not re.search(r"\bReturned\s+By\b", line_text, re.IGNORECASE):
            continue

        label_left = min(word["x0"] for word in line)
        for candidate_line in word_lines[line_index + 1:]:
            if candidate_line[0]["top"] <= max(word["bottom"] for word in line):
                continue
            name_words = [
                word for word in candidate_line
                if label_left - 10 <= word["x0"] <= label_left + 250
            ]
            if name_words:
                return " ".join(
                    word["text"]
                    for word in sorted(name_words, key=lambda word: word["x0"])
                ).strip()
    return ""

def extract_customer_name_label(text):
    lines = [line.strip() for line in str(text or "").splitlines()]
    for line_index, line in enumerate(lines):
        match = re.search(
            r"\bCUSTOMER\s+NAME\s*[:\-]?\s*(.*)$",
            line,
            re.IGNORECASE
        )
        if not match:
            continue

        customer_name = match.group(1).strip(" :-\t")
        if not customer_name:
            for candidate in lines[line_index + 1:]:
                candidate = candidate.strip(" :-\t")
                if not candidate:
                    continue
                if re.match(
                    r"^(?:INVOICE|DATE|NDC|LOT|EXP(?:IRY|IRATION)?|"
                    r"DESCRIPTION|REMIT\s+TO)\b",
                    candidate,
                    re.IGNORECASE
                ):
                    break
                customer_name = candidate
                break
        if customer_name:
            return customer_name
    return ""

def extract_remit_payment_to_name(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        if not pdf.pages:
            return ""

        page = pdf.pages[0]
        words = page.extract_words(x_tolerance=2, y_tolerance=3)
        header_lines = []
        for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
            matching_line = next(
                (
                    line for line in header_lines
                    if abs(line[0]["top"] - word["top"]) <= 2
                ),
                None
            )
            if matching_line is None:
                header_lines.append([word])
            else:
                matching_line.append(word)

        customer_names = {
            name: [
                keyword.casefold()
                for keyword in config["keywords"]
            ]
            for name, config in CUSTOMER_CONFIG.items()
            if name != "GENERAL"
        }
        for line in header_lines:
            line = sorted(line, key=lambda word: word["x0"])
            line_top = line[0]["top"]
            if not (
                page.height * 0.18 <= line_top <= page.height * 0.36
                and min(word["x0"] for word in line) <= page.width * 0.23
            ):
                continue

            left_column_words = [
                word for word in line
                if word["x0"] <= page.width * 0.23
            ]
            line_text = " ".join(
                word["text"] for word in left_column_words
            ).strip()
            normalized_line = line_text.casefold()
            if "contact" in normalized_line or "@" in normalized_line:
                continue
            for name, keywords in customer_names.items():
                if any(keyword in normalized_line for keyword in keywords):
                    return line_text

    return ""

def extract_wholesaler_information_name(text, page=None):
    if page is not None:
        words = page.extract_words(x_tolerance=2, y_tolerance=3)
        ordered_words = sorted(
            words,
            key=lambda word: (word["top"], word["x0"])
        )
        for index, word in enumerate(ordered_words):
            if word["text"].casefold().strip(":") != "wholesaler":
                continue
            information_word = next(
                (
                    candidate for candidate in ordered_words[index + 1:]
                    if abs(candidate["top"] - word["top"]) <= 3
                    and candidate["x0"] >= word["x1"] - 2
                    and candidate["text"].casefold().strip(":")
                    == "information"
                ),
                None
            )
            if information_word is None:
                continue

            column_left = word["x0"] - 10
            section_bottom = max(word["bottom"], information_word["bottom"])
            section_words = [
                candidate for candidate in ordered_words
                if candidate["top"] > section_bottom
                and candidate["x0"] >= column_left
            ]
            section_lines = []
            for candidate in section_words:
                matching_line = next(
                    (
                        line for line in section_lines
                        if abs(line[0]["top"] - candidate["top"]) <= 2.5
                    ),
                    None
                )
                if matching_line is None:
                    section_lines.append([candidate])
                else:
                    matching_line.append(candidate)

            customer_parts = []
            for line in section_lines:
                line_text = " ".join(
                    item["text"]
                    for item in sorted(line, key=lambda item: item["x0"])
                ).strip()
                if not line_text:
                    continue
                if re.match(r"^\d", line_text):
                    break
                if re.search(
                    r"\b(?:AVE(?:NUE)?|ROAD|RD|STREET|ST|BOULEVARD|BLVD|"
                    r"DRIVE|DR|SUITE|STE|FLOOR|HIGHWAY|HWY)\b",
                    line_text,
                    re.IGNORECASE
                ):
                    break
                if re.fullmatch(
                    r"[A-Z0-9_-]{3,}",
                    line_text,
                    re.IGNORECASE
                ) and re.search(r"\d", line_text):
                    continue
                if re.search(
                    r"\b(?:DEA|CONTACT|PHONE|NDC|LOT|EXP(?:IRY|IRATION)?|"
                    r"DATE|PRODUCT|DESCRIPTION)\b",
                    line_text,
                    re.IGNORECASE
                ):
                    break
                customer_parts.append(line_text)
            if customer_parts:
                return " ".join(customer_parts)

    lines = [line.strip() for line in str(text or "").splitlines()]
    for line_index, line in enumerate(lines):
        section_match = re.search(
            r"\bWholesaler\s+Information\s*:?\s*(.*)$",
            line,
            re.IGNORECASE
        )
        if not section_match:
            continue

        candidates = []
        inline_value = section_match.group(1).strip()
        if inline_value:
            candidates.append(inline_value)
        candidates.extend(lines[line_index + 1:line_index + 7])

        for candidate in candidates:
            candidate = re.sub(r"\s+", " ", candidate).strip(" :-")
            if not candidate:
                continue
            address_start = re.search(
                r"\b(?:\d{1,6}\s+(?=[A-Z])|P\.?\s*O\.?\s+BOX\b|"
                r"POST OFFICE BOX\b|"
                r"\d{1,6}\s+.*?\b(?:AVE(?:NUE)?|ROAD|RD|STREET|ST|"
                r"BOULEVARD|BLVD|DRIVE|DR|SUITE|STE|FLOOR|HIGHWAY|HWY)\b)",
                candidate,
                re.IGNORECASE
            )
            if address_start:
                candidate = candidate[:address_start.start()].strip()
            candidate_parts = candidate.split()
            while candidate_parts and re.fullmatch(
                r"[A-Z0-9_-]{3,}",
                candidate_parts[0],
                re.IGNORECASE
            ) and re.search(r"\d", candidate_parts[0]):
                candidate_parts.pop(0)
            candidate = " ".join(candidate_parts).strip()
            if not candidate:
                continue
            if re.search(
                r"\b(?:NDC|LOT|EXP(?:IRY|IRATION)?|DATE|PRODUCT|DESCRIPTION)\b",
                candidate,
                re.IGNORECASE
            ):
                continue
            return candidate
    return ""

def extract_header_details(pdf_path):
    remit_to = ""
    invoice_date = ""
    customer_name = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:2]:
            text = extract_page_text(page)
            if not text:
                continue
            lines = text.split("\n")
            # MULTI-LINE REMIT TO BLOCK
            collecting = False
            remit_lines = []
            for line in lines:
                line_clean = line.strip()
                # START
                if re.search(r"Remit\s*To", line_clean, re.I):
                    collecting = True
                    line_clean = re.sub(
                        r"Remit\s*To[:\-]?",
                        "",
                        line_clean,
                        flags=re.I
                    ).strip()
                    if line_clean:
                        remit_lines.append(line_clean)
                    continue
                # STOP (SAFE)
                if collecting and re.search(r"(Page\s+\d+)", line_clean, re.I):
                    break
                # COLLECT
                if collecting:
                    remit_lines.append(line_clean)
            remit_to = " ".join(remit_lines).strip()
            # FALLBACK → SEARCH FULL TEXT IF KEYWORD MISSING
            rt_lower = remit_to.lower()
            full_text_lower = text.lower()
            if not any(x in rt_lower for x in ["mckesson", "cardinal", "cencora", "sam's club", "sams club", "sam club"]):
                if "mckesson" in full_text_lower or "@mckesson" in full_text_lower or "psas" in full_text_lower:
                    remit_to += " mckesson"
                elif "cardinal" in full_text_lower or "albertsons" in full_text_lower or "cvs" in full_text_lower:
                    remit_to += " cardinal"
                elif any(
                    name in full_text_lower
                    for name in (
                        "cencora",
                        "amerisourcebergen",
                        "amerisource",
                        "walgreens"
                    )
                ):
                    remit_to += " cencora"
                elif "sam's club" in full_text_lower or "sams club" in full_text_lower or "sam club" in full_text_lower:
                    remit_to += " sam's club"
            # CUSTOMER IDENTIFICATION (FINAL FIX)
            rt_lower = remit_to.lower()
            returned_by_name = extract_returned_by_name(page)
            wholesaler_information_name = (
                extract_wholesaler_information_name(text, page)
            )
            labeled_customer_name = extract_customer_name_label(text)
            from_henry_schein_match = re.search(
                r"\bFROM\s*:\s*(HENRY\s+SCHEIN(?:\s+INC\.?)?)\b",
                text,
                re.IGNORECASE
            )
            if from_henry_schein_match:
                customer_name = from_henry_schein_match.group(1).upper().rstrip(" .")
                if not customer_name.endswith(" INC"):
                    customer_name = f"{customer_name} INC"
                customer_name = f"{customer_name}."
            elif labeled_customer_name:
                customer_name = labeled_customer_name
            elif wholesaler_information_name:
                customer_name = wholesaler_information_name
            elif customer_name and customer_name != "UNKNOWN":
                pass
            elif any(x in rt_lower for x in ["mckesson", "@mckesson", "psas"]):
                customer_name = "MCKESSON"
            elif any(x in rt_lower for x in ["cardinal", "cvs", "albertsons"]):
                customer_name = "CARDINAL"
            elif any(x in rt_lower for x in [
                "cencora",
                "amerisourcebergen",
                "amerisource",
                "walgreens",
                "cgp"
            ]):
                customer_name = "CENCORA"
            elif returned_by_name:
                customer_name = returned_by_name
            else:
                processed_for_name = extract_processed_for_name(page)
                if processed_for_name:
                    customer_name = processed_for_name
                elif not customer_name:
                    customer_name = "UNKNOWN"
            # INVOICE DATE (KEEP SAME)
            claim_date_match = re.search(
                r"\b(?:Claim|CLM)\s*Date\s*[:\-]?\s*"
                r"(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                text,
                re.I
            )
            if claim_date_match:
                parsed_claim_date = parse_date_value(claim_date_match.group(1))
                if not pd.isna(parsed_claim_date):
                    invoice_date = parsed_claim_date.strftime("%m/%d/%Y")
            else:
                date_match = re.search(
                    r"\b(?:Created|Invoice\s+Date|Processed)\b"
                    r"\s*[:\-]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                    text,
                    re.I
                )
                if not date_match:
                    for candidate_match in re.finditer(
                        r"\bDate\s*[:\-]?\s*"
                        r"(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
                        text,
                        re.I
                    ):
                        preceding_text = text[
                            max(0, candidate_match.start() - 12):
                            candidate_match.start()
                        ]
                        if not re.search(
                            r"\bExp(?:iry)?[.,]?\s*$",
                            preceding_text,
                            re.IGNORECASE
                        ):
                            date_match = candidate_match
                            break
                if date_match:
                    parsed_date = parse_date_value(date_match.group(1))
                    if not pd.isna(parsed_date):
                        invoice_date = parsed_date.strftime("%m/%d/%Y")
            if remit_to and invoice_date:
                break
    return remit_to, invoice_date, customer_name
# EXTRACT TOTALS (PHARMALINK)
def extract_totals(pdf_path):
    total_qty = ""
    total_amount = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[::-1]:  # read from last page
            text = extract_page_text(page)
            if not text:
                continue
            qty_match = re.search(r"Total\s+Qty\s+(\d+)", text, re.I)
            amt_match = re.search(r"Total\s+\$([\d,\.]+)", text, re.I)
            if qty_match:
                total_qty = qty_match.group(1)
            if amt_match:
                total_amount = amt_match.group(1)
            if total_qty or total_amount:
                break
    return total_qty, total_amount
# MAIN LOOP
for file in pdf_files:
    if file.startswith("~$"):
        continue
    if not file.lower().endswith(".pdf"):
        continue
    pdf_path = os.path.join(PDF_DIR, file)
    # PREFIX + GROUP EXTRACTION
    # Get prefix and its configured pricing details.
    prefix_value, prefix_details = get_file_prefix_details(file)
    prefix_in_list = bool(prefix_details)
    print(f"Processing {file} with prefix '{prefix_value}' (found in list: {prefix_in_list})")
    # Extract individual values
    group_value = str(prefix_details.get("Group", "")).strip().upper()
    pricing_value = str(prefix_details.get("Pricing", "")).strip()
    customer_type = str(
        prefix_details.get("Type of Customer", "")
    ).strip()
    normalized_group_value = re.sub(
        r"[^A-Z0-9]", "", str(group_value).upper()
    )
    normalized_customer_type = re.sub(
        r"[^A-Z0-9]", "", customer_type.upper()
    )
    is_third_party_group = (
        "THIRDPARTY" in normalized_group_value
        or "THIRDPARTY" in normalized_customer_type
        or not prefix_in_list
    )
    is_mha_gpo_cencora = str(prefix_value).strip().upper().startswith("MHA")
    if is_mha_gpo_cencora:
        pricing_value = "  Cencora Indirect Contract Pricing"
    standard_fallback_comment = (
        "Standard pricing given"
        if is_third_party_group or not prefix_in_list
        else "Standard pricing approved as there was no contract pricing found"
    )
    pdf_display_name = os.path.splitext(file)[0]
    pdf_name = pdf_display_name
    if not pdf_name.upper().startswith("DM#"):
        pdf_name = f"DM#{pdf_name}"
    excel_path = os.path.join(
        EXCEL_DIR,
        f"{pdf_name}- Processed File.xlsx"
    )
    lines = extract_lines(pdf_path)
    fallback_export_state = {
        "excel_path": excel_path,
        "pdf_name": os.path.splitext(file)[0],
        "lines": lines,
        "rows": [],
        "customer_name": "",
        "invoice_date": "",
        "remit_to": ""
    }
    # print(f"\n[PDF DEBUG] Extracted lines for {file} ({len(lines)} lines):")
    for line_number, line in enumerate(lines, start=1):
        print(f"[PDF DEBUG] {line_number:04d}: {line}")
    ndc_candidates = [
        (line_number, match.group(0), line)
        for line_number, line in enumerate(lines, start=1)
        for match in re.finditer(r"\b\d{10,11}\b", line)
    ]
    print(
        f"[PDF DEBUG] NDC candidates in extracted text for {file}: "
        f"{len(ndc_candidates)}"
    )
    for line_number, ndc, line in ndc_candidates:
        print(
            f"[PDF DEBUG] NDC candidate {ndc} at extracted line "
            f"{line_number}: {line}"
        )
    vendor = detect_vendor(" ".join(lines))
    print(f"[PDF DEBUG] Detected vendor for {file}: {vendor}")
    combined_pdf_text = " ".join(lines)
    normalized_pdf_text = re.sub(
        r"[^a-z0-9]+",
        " ",
        combined_pdf_text.casefold()
    )
    is_composite_packing_list = re.search(
        r"\bcomposite\s+packing\s+list\b",
        normalized_pdf_text
    ) is not None
    is_pharmalink_units_in_pkg_report = (
        "pharmalink" in normalized_pdf_text
        and "return goods invoice" in normalized_pdf_text
        and all(
            re.search(rf"\b{label}\b", normalized_pdf_text)
            for label in ("units", "pkg", "full", "partial")
        )
    )
    if is_pharmalink_units_in_pkg_report:
        print(
            "[PDF DEBUG] PharmaLink Full/Partial layout detected; "
            "QTY and PARTIAL come from their own columns."
        )
    has_full_partial_quantity_table = all(
        re.search(pattern, normalized_pdf_text)
        for pattern in (
            r"\bndc\b",
            r"\bdescription\b",
            r"\blot\b",
            r"\bexp(?:\s+date)?\b",
            r"\bunits?\s+in\s+pkg\b",
            r"\bfull\s+qty\b",
            r"\bpartial\s+qty\b"
        )
    )
    is_return_goods_quantity_invoice = (
        (
            "return goods invoice" in normalized_pdf_text
            and all(
                re.search(rf"\b{label}\b", normalized_pdf_text)
                for label in (
                    "ndc",
                    "description",
                    "lot",
                    "full",
                    "partial"
                )
            )
        )
        or has_full_partial_quantity_table
    )
    is_mhb_return_goods_invoice = (
        "return goods invoice" in combined_pdf_text.casefold()
        and "lifestar pharma llc" in combined_pdf_text.casefold()
        and re.search(
            r"\bDebit\s+Memo\s*:?\s*MHB",
            combined_pdf_text,
            re.IGNORECASE
        ) is not None
    )
    if is_mhb_return_goods_invoice:
        vendor = "PACKINGSLIP"
    elif is_return_goods_quantity_invoice:
        vendor = "PACKINGSLIP"
    include_customer_sales_verification = not is_third_party_group
    rows = []
    summary = {}
    summary_rows = []
    right_summary_rows = []
    remit_to, header_invoice_date, customer_name = extract_header_details(
        pdf_path
    )
    invoice_date = (
        header_invoice_date
        or extracted_invoice_date_from_pdf(pdf_path)
    )
    if is_composite_packing_list:
        rows = parse_composite_packing_list(pdf_path)
    elif is_mhb_return_goods_invoice:
        rows = parse_mhb_return_goods_invoice(
            pdf_path,
            force_units_in_pkg=is_pharmalink_units_in_pkg_report
        )
    elif is_return_goods_quantity_invoice:
        print(
            "[PDF DEBUG] Return Goods Invoice with Full/Partial Qty "
            "detected; using the shared column/text parser."
        )
        rows = parse_mhb_return_goods_invoice(
            pdf_path,
            force_units_in_pkg=is_pharmalink_units_in_pkg_report
        )
    elif vendor == "CARDINAL_RETURN":
        rows = parse_cardinal_purchase_order_return(pdf_path)
    elif vendor == "SOUTHPOINTE":
        rows = parse_south_pointe_debit_memo(pdf_path)
    elif vendor == "ARK_RETURN":
        rows = parse_manufacturer_packing_slip(
            pdf_path,
            header_lookback=110,
            include_strength_in_description=True
        )
    elif vendor == "QUALANEX_RETURN_FORM":
        rows = parse_flattened_debit_memo(lines)
    elif vendor == "HENRYSCHEIN":
        rows = parse_henry_schein_debit_memo(pdf_path)
    elif vendor == "NPR":
        rows = parse_npr_debit_memo(pdf_path)
    elif vendor == "PHARMALINK":
        rows = parse_pharmalink_v2(pdf_path)
        remit_payment_to_name = extract_remit_payment_to_name(pdf_path)
        if remit_payment_to_name:
            remit_to = remit_payment_to_name
            customer_name = remit_payment_to_name
            print(f"Remit Payment To Name extracted: {remit_payment_to_name}")
    elif vendor == "PHARMALOGISTICS":
        rows = parse_pharmalogistics(pdf_path)
    elif vendor in {
        "INMAR",
        "PACKINGSLIP",
        "RETURNGOODS",
        "RETURNFORM"
    }:
        if vendor == "RETURNFORM":
            rows = parse_return_form(pdf_path)
        elif vendor == "RETURNGOODS":
            rows = parse_return_goods_packing_list(pdf_path)
        elif vendor == "PACKINGSLIP":
            if re.search(
                r"\bManufacturer\s+Packing\s+Slip\b",
                " ".join(lines),
                re.IGNORECASE
            ):
                rows = parse_manufacturer_packing_slip(pdf_path)
            else:
                rows = parse_packing_slip(pdf_path)
        else:
            rows = parse_inmar(pdf_path)
        if vendor == "RETURNFORM":
            return_form_customer, return_form_date = (
                extract_return_form_header(pdf_path)
            )
            if return_form_customer:
                customer_name = return_form_customer
            if return_form_date:
                invoice_date = return_form_date
    if not rows and vendor not in {
        "QUALANEX_RETURN_FORM",
        "SOUTHPOINTE",
        "ARK_RETURN"
    }:
        rows = parse_header_driven_pdf(pdf_path)
    normalized_customer_name = extract_customer_name(customer_name)
    if normalized_customer_name:
        customer_name = normalized_customer_name
    if vendor == "CARDINAL_RETURN":
        customer_name = "Capital Wholesale"
    if vendor == "SOUTHPOINTE":
        customer_name = "SOUTH POINTE"
    if vendor == "ARK_RETURN":
        customer_name = "CARDINAL HEALTH"
    tracker_wholesaler_name = os.environ.get(
        "AI_PHARMA_TRACKER_WHOLESALER_NAME",
        ""
    ).strip()
    if tracker_wholesaler_name:
        customer_name = tracker_wholesaler_name
        print(
            "[Tracker] Using Wholesaler Name as customer name: "
            f"{customer_name}"
        )
    customer_detection_text = (
        tracker_wholesaler_name
        if tracker_wholesaler_name
        else f"{remit_to} {customer_name}"
    )
    is_mckesson_customer = (
        "MCKESSON" in customer_detection_text.upper()
        or detect_customer(customer_detection_text) == "MCKESSON"
    )
    sales_check_customer = (
        detect_customer(customer_detection_text)
        if include_customer_sales_verification
        else "GENERAL"
    )
    general_sales_lookup_ready = True
    fallback_export_state.update({
        "rows": rows,
        "customer_name": customer_name,
        "invoice_date": invoice_date,
        "remit_to": remit_to
    })
    if not rows:
        print(f"No rows parsed from {file} (detected vendor: {vendor})")
        if is_mhb_return_goods_invoice:
            print(
                "[PDF ERROR] MHB return-goods item rows could not be "
                "parsed; raw-text fallback was skipped."
            )
            fallback_export_state = None
            continue
        if vendor in {
            "QUALANEX_RETURN_FORM",
            "SOUTHPOINTE",
            "ARK_RETURN"
        }:
            print(
                f"[PDF ERROR] {vendor} was recognized, but no structured "
                "product rows were extracted; raw text export was skipped."
            )
            fallback_export_state = None
            continue
        save_extraction_fallback()
        fallback_export_state = None
        continue
    if vendor in {
        "HENRYSCHEIN",
        "NPR",
        "INMAR",
        "PACKINGSLIP",
        "RETURNGOODS",
        "RETURNFORM",
        "CARDINAL_RETURN",
        "SOUTHPOINTE",
        "ARK_RETURN",
        "QUALANEX_RETURN_FORM"
    }:
        invoice_date_obj = pd.to_datetime(
            invoice_date,
            format="%m/%d/%Y",
            errors="coerce"
        )
        # FINAL CONTRACT PRICING DECISION ENGINE (NEW FIX)
        try:
            def normalize(val):
                return re.sub(r'[^A-Z0-9]', '', str(val).upper().strip())
            prefix_clean = str(prefix_value).strip().upper()
            group_clean = str(group_value).strip().upper()
            pricing_clean = str(pricing_value).strip().upper()
            customer_clean = str(customer_name).strip().upper()
            configured_owner_key, configured_mop = get_contract_owner_and_mop(
                pricing_value,
                group_value
            )
            mop_value = configured_mop
            is_indirect = mop_value == "I"
            owner_name = configured_owner_key or normalize(group_clean)
            owner_name = owner_name.strip().upper()
            print(f"Contract Mode: {'INDIRECT' if is_indirect else 'DIRECT'}")
            print(f"Owner Filter: {owner_name}")
            print(f"MOP: {mop_value}")
            # STEP 3: FILTER CONTRACT PRICING
            temp_lookup = lookup_df.copy()
            temp_lookup["Owner Name"] = temp_lookup["Owner Name"].astype(str).str.upper().str.strip()
            # SMART OWNER MATCH (FIXED)
            group_key = owner_name
            customer_key = customer_clean        # CARDINAL
            owner_names_clean = temp_lookup["Owner Name"].apply(normalize)
            if is_mha_gpo_cencora:
                owner_match = owner_names_clean.eq("MHAGPOCENCORA")
            elif is_indirect:
                if normalize(configured_owner_key) == "CENCORA":
                    owner_match = owner_names_clean.isin({
                        "CENCORAPHARMAGEN",
                        "PHARMACYSELECTCENCORA"
                    })
                else:
                    configured_owner_match = (
                        owner_names_clean.str.contains(
                            configured_owner_key,
                            na=False,
                            regex=False
                        )
                        if configured_owner_key
                        else pd.Series(False, index=temp_lookup.index)
                    )
                    normalized_group = normalize(group_clean)
                    normalized_customer = normalize(customer_key)
                    group_owner_match = (
                        owner_names_clean.str.contains(
                            normalized_group,
                            na=False,
                            regex=False
                        )
                        & owner_names_clean.str.contains(
                            normalized_customer,
                            na=False,
                            regex=False
                        )
                        if normalized_group and normalized_customer
                        else pd.Series(False, index=temp_lookup.index)
                    )
                    owner_match = configured_owner_match | group_owner_match
            elif configured_owner_key:
                owner_match = owner_names_clean.str.startswith(
                    configured_owner_key,
                    na=False
                )
            elif customer_clean == "CARDINAL":
                owner_match = owner_names_clean.str.contains(
                    r"CARDINAL(?:PRIMARY|BACKUP)",
                    na=False,
                    regex=True
                )
            else:
                owner_match = owner_names_clean.str.contains(
                    normalize(group_key),
                    na=False,
                    regex=False
                )
            filtered_lookup_df = temp_lookup[owner_match].copy()
            # STEP 4: APPLY MOP FILTER (CRITICAL)
            if "MOP" in temp_lookup.columns and configured_mop:
                normalized_mops = filtered_lookup_df["MOP"].map(
                    normalize_contract_mop
                )
                if configured_mop == "D,I":
                    filtered_lookup_df = filtered_lookup_df[
                        normalized_mops.isin({"D", "I"})
                    ]
                else:
                    filtered_lookup_df = filtered_lookup_df[
                        normalized_mops == mop_value
                    ]
            # STEP 5: DATE FILTER
            if not pd.isna(invoice_date_obj):
                filtered_lookup_df = filtered_lookup_df[
                (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date_obj) &
                (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") > invoice_date_obj)
            ]
            # STEP 6: FALLBACK LOGIC
            if filtered_lookup_df.empty:
                print("No contract matched owner, MOP, and invoice date")
            # STEP 7: FINAL CLEANUP
            filtered_lookup_df["NDC_MATCH"] = (
                filtered_lookup_df["Product Ref Id"]
                .astype(str)
                .str.replace("-", "")
                .str.strip()
            )
            filtered_lookup_df = (
                filtered_lookup_df
                .sort_values(
                    by=["Price", "Start Date", "End Date"],
                    ascending=[True, False, False]
                )
                .drop_duplicates(subset=["NDC_MATCH"], keep="first")
            )
            print(f"Final Contract Rows: {len(filtered_lookup_df)}")
        except Exception as e:
            print("Contract pricing logic failed:", e)
        # CONTRACT PRICING FILTER (FINAL FIX)
        pricing_clean = str(pricing_value).strip().upper()
        print("pricing clean",pricing_clean)
         # CASE 1: WAC PRICING → FORCE DEFAULT WAC PRICE
        if pricing_clean in ["WAC PRICING", "WAC PRICE"]:
            print("WAC Pricing detected → forcing DEFAULT WAC PRICE")
            # CLEAN Owner Name FIRST (VERY IMPORTANT)
            lookup_df["Owner Name Clean"] = (
                lookup_df["Owner Name"]
                .astype(str)
                .str.upper()
                .str.replace(r'[^A-Z0-9]', '', regex=True)
                .str.strip()
            )
            # CLEAN TARGET VALUE
            target = "DEFAULTWACPRICE"
            # Step 1: Match using CLEANED value (NOT raw text)
            filtered_lookup_df = lookup_df[
                lookup_df["Owner Name Clean"].str.contains(target, na=False)
            ].copy()
            print("WAC rows before date filter:", len(filtered_lookup_df))
            # Step 2: Apply date filter safely
            if pd.isna(invoice_date):
                filtered_lookup_df = filtered_lookup_df.iloc[0:0].copy()
            else:
                filtered_lookup_df = filtered_lookup_df[
                    (pd.to_datetime(filtered_lookup_df["Start Date"], errors="coerce") <= invoice_date) &
                    (pd.to_datetime(filtered_lookup_df["End Date"], errors="coerce") > invoice_date)
                ]
            print("WAC rows after date filter:", len(filtered_lookup_df))
            # Do not apply a contract outside its active date range.
            if filtered_lookup_df.empty:
                print(
                    "No valid DEFAULT WAC contract for invoice date; "
                    "no contract price will be applied"
                )
            print("Final WAC rows:", len(filtered_lookup_df))
        # CASE 2: NON-WAC → NORMAL FLOW
        else:
            filtered_lookup_df = filter_contract_rows_for_pricing(
                lookup_df,
                pricing_value,
                group_value,
                invoice_date
            )
        # COMMON CLEANUP (VERY IMPORTANT)
        filtered_lookup_df["NDC_MATCH"] = (
            filtered_lookup_df["Product Ref Id"]
            .astype(str)
            .str.replace("-", "")
            .str.strip()
        )
        filtered_lookup_df = filtered_lookup_df.sort_values(
            by=["Price", "Start Date", "End Date"],
            ascending=[True, False, False]
        ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
        # FIX LOG (IMPORTANT)
        if pricing_clean == "WAC PRICING" or pricing_clean == "WAC PRICE":
            print("Filtering Contract Pricing for Owner: DEFAULT WAC PRICE")
        else:
            print(f"Filtering Contract Pricing for Owner: {group_value}")
            print(f"Rows found: {len(filtered_lookup_df)}")
            print(f"Detected Prefix: {prefix_value} → Group: {group_value} → Pricing: {pricing_value} → Customer: {customer_type}")
        # DETERMINE SALES TYPE BASED ON REMIT TO
        sales_type = detect_customer(customer_detection_text)
        # FINAL SAFETY (NEVER UNKNOWN BREAK)
        if sales_type not in ["MCKESSON", "CENCORA", "CARDINAL"]:
            print(f"Unknown customer detected → Using GENERAL SALES")
            sales_type = "GENERAL"
        sales_identity = tracker_wholesaler_name or remit_to
        if sales_identity:
            rt = sales_identity.lower()
            if "mckesson" in rt:
                sales_type = "MCKESSON"
            elif "cencora" in rt or "walgreen" in rt:
                sales_type = "CENCORA"
   
    if str(pricing_value).strip().upper() not in {"WAC PRICING", "WAC PRICE"}:
        filtered_lookup_df = filter_contract_rows_for_pricing(
            lookup_df,
            pricing_value,
            group_value,
            invoice_date
        )
    normalized_pricing_value = re.sub(
        r"[^A-Z0-9]",
        "",
        str(pricing_value).upper()
    )
    if "WALGREENSBOOTSALLIANCE" in normalized_pricing_value:
        print(
            "Walgreens pricing detected; filtering Contract Description "
            "without Contract Owner Name:",
            repr(pricing_value)
        )
        filtered_lookup_df = lookup_df.copy()
        contract_description_column = next(
            (
                column for column in filtered_lookup_df.columns
                if re.sub(r"[^A-Z0-9]", "", str(column).upper())
                == "CONTRACTDESCRIPTION"
            ),
            None
        )
        if contract_description_column is None:
            print(
                "Walgreens contract filter cannot run: "
                "'Contract Description' column is missing"
            )
            filtered_lookup_df = filtered_lookup_df.iloc[0:0].copy()
        else:
            contract_descriptions = filtered_lookup_df[
                contract_description_column
            ].astype(str)
            normalized_descriptions = contract_descriptions.map(
                lambda value: re.sub(r"[^A-Z0-9]", "", value.upper())
            )
            walgreens_description_match = normalized_descriptions.eq(
                "WALGREENS"
            )
            filtered_lookup_df = filtered_lookup_df.loc[
                walgreens_description_match
            ].copy()
            invoice_date_value = parse_date_value(invoice_date)
            start_dates = filtered_lookup_df["Start Date"].map(
                parse_date_value
            )
            end_dates = filtered_lookup_df["End Date"].map(parse_date_value)
            active_date_match = (
                start_dates.notna()
                & end_dates.notna()
                & start_dates.le(invoice_date_value)
                & end_dates.gt(invoice_date_value)
            ) if not pd.isna(invoice_date_value) else pd.Series(
                False,
                index=filtered_lookup_df.index,
                dtype=bool
            )
            filtered_lookup_df = filtered_lookup_df.loc[
                active_date_match
            ].copy()
            filtered_lookup_df["Start Date"] = start_dates.loc[
                active_date_match
            ]
            filtered_lookup_df["End Date"] = end_dates.loc[
                active_date_match
            ]
            print(
                "Active Walgreens contract-description rows:",
                len(filtered_lookup_df)
            )
    print(f"[PDF DEBUG] Parsed row dictionaries for {file}:")
    for row_number, row in enumerate(rows, start=1):
        print(f"[PDF DEBUG] Row {row_number}: {row}")
    df = pd.DataFrame(rows)
    if "LOT#" in df.columns:
        df["LOT#"] = (
            df["LOT#"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.replace(r"^-+\s*", "", regex=True)
        )
    if "NDC PREFIX" not in df.columns:
        df["NDC PREFIX"] = ""
    for output_column, source_column in (
        ("UNIT COST", "UNIT_PRICE"),
        ("EXTENDED COST", "EXTENDED_PRICE")
    ):
        if source_column not in df.columns:
            continue
        source_values = df[source_column].replace(
            r"^\s*$",
            pd.NA,
            regex=True
        )
        if output_column in df.columns:
            existing_values = df[output_column].replace(
                r"^\s*$",
                pd.NA,
                regex=True
            )
            df[output_column] = existing_values.combine_first(source_values)
        else:
            df[output_column] = source_values
    third_party_low_credit = False
    third_party_credit_comment = THIRD_PARTY_LOW_CREDIT_COMMENT
    short_dated_no_return_comment = (
        "Denied : Lot sold Short Dated and with a "
        "condition of No Return"
    )
    print(f"Parsed {len(df)} rows from {file}")
    print(f"[PDF DEBUG] DataFrame after cost-column normalization for {file}:")
    print(df.to_string(index=False))
    df["SAP NDC"] = df["NDC/UPC"].apply(
        lambda value: format_ndc(value)
        if len(normalize_ndc(value)) in {10, 11}
        else ""
    )
    df["__order"] = range(len(df))
    df["NDC_MATCH"] = (
    df["NDC/UPC"]
    .astype(str)
    .str.replace("-", "", regex=False)
    .str.strip()
    )    
    df["Prefix"] = prefix_value
    df["Group"] = group_value
    df["Pricing"] = pricing_value
    df["Type of Customer"] = customer_type
    df["__is_third_party"] = is_third_party_group
    df["PDF_ROW_ID"] = range(len(df))                              
if "df" not in locals():
    raise SystemExit(
        "No rows were parsed from any PDF. Check that the PDF folder "
        "contains a supported report with readable item rows."
    )
# FORCE TYPE COLUMN FIRST (NO DATA DAMAGE)
if "State" in df.columns:
    cols = list(df.columns)
    cols.remove("State")
    cols.insert(0, "State")
    df = df[cols]
# LOOKUP MERGE (FIXED - FORMAT SAFE)
pdf_ndc_set = set(df["NDC/UPC"].astype(str).str.strip())
lookup_ndc_set = set(lookup_df["Product Ref Id"].astype(str).str.strip())
common = pdf_ndc_set.intersection(lookup_ndc_set)
try:
    # SAFE MERGE (NO ROW DUPLICATION)
    df["NDC_MATCH"] = (
        df["NDC/UPC"].map(normalize_ndc)
    )
    filtered_lookup_df["NDC_MATCH"] = (
        filtered_lookup_df["Product Ref Id"]
        .map(normalize_ndc)
    )
    standard_df["NDC_MATCH"] = (
        standard_df["NDC"]
        .map(normalize_ndc)
    )
    standard_df["Standard Price"] = pd.to_numeric(
        standard_df["Standard Price"]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    standard_df = standard_df.loc[
        standard_df["NDC_MATCH"].ne("")
        & standard_df["Standard Price"].notna()
    ].drop_duplicates(subset=["NDC_MATCH"], keep="first")
    standard_price_map = (
        standard_df.set_index("NDC_MATCH")["Standard Price"].to_dict()
    )
    # REMOVE DUPLICATES
    filtered_lookup_df = filtered_lookup_df.sort_values(
        by=["Price", "Start Date", "End Date"],
        ascending=[True, False, False]
    ).drop_duplicates(subset=["NDC_MATCH"], keep="first")
    if "Price" not in filtered_lookup_df.columns:
         raise Exception("'Price' column not found in lookup file")
    contract_price_map = (
        filtered_lookup_df
        .drop_duplicates(subset=["NDC_MATCH"], keep="first")
        .set_index("NDC_MATCH")["Price"]
        .to_dict()
        if prefix_in_list and not is_third_party_group
        else {}
    )
    if not prefix_in_list:
        print(
            f"Prefix {prefix_value!r} has no prefix-sheet details; "
            "using standard pricing only"
        )
    pricing_ndcs = df["SAP NDC"].where(
        df["SAP NDC"].map(normalize_ndc).ne(""),
        df["NDC/UPC"]
    )
    df["Contract Price"] = pricing_ndcs.map(
        lambda value: lookup_ndc_price(value, contract_price_map)
    )
    df["Standard Price"] = pricing_ndcs.map(
        lambda value: lookup_standard_price(value, standard_price_map)
    )
    # FINAL PRICE LOGIC (FIXED)
    df["Contract Price"] = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    ).map(round_money)
    df["Standard Price"] = pd.to_numeric(
        df["Standard Price"], errors="coerce"
    ).map(round_money)
    # FINAL PRICE (priority: Contract → Standard)
    df["Unit Price approved by Lifestar"] = df["Contract Price"].combine_first(df["Standard Price"]).map(round_money)
    # COMMENTS
    df["Customer Comments"] = ""
    default_contract_pricing_name = get_contract_pricing_comment(
        pricing_value,
        group_value
    )
    df.loc[
        df["Contract Price"].notna(),
        "Customer Comments"
    ] = default_contract_pricing_name
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].notna(),
        "Customer Comments"
    ] = standard_fallback_comment
    if not prefix_in_list:
        product_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False,
            na=False
        )
        df.loc[product_rows, "Customer Comments"] = "Standard pricing given"

    # DOSAGE STRUCTURE FIX (NO EXTRA COLUMN)
    try:       
        df["NDC_MATCH"] = (
            df["SAP NDC"]
            .astype(str)
            .str.replace(r"\D", "", regex=True)
            .str.strip()
        )
        df = df.merge(                                                                       # Merge dosage data
            dosage_df,
            on="NDC_MATCH",
            how="left",
            validate="many_to_one"
        )
        dimension_values = {}
        if "Dimensions" in dosage_df.columns:
            for _, dosage_row in dosage_df.iterrows():
                dosage_ndc = normalize_ndc(
                    dosage_row.get("NDC_MATCH", "")
                )
                dimension = dosage_row.get("Dimensions", "")
                if not dosage_ndc or pd.isna(dimension):
                    continue
                ndc_aliases = {dosage_ndc}
                if len(dosage_ndc) == 10:
                    ndc_aliases.add("0" + dosage_ndc)
                    ndc_aliases.add(
                        dosage_ndc[:5] + "0" + dosage_ndc[5:]
                    )
                elif len(dosage_ndc) == 11:
                    if dosage_ndc.startswith("0"):
                        ndc_aliases.add(dosage_ndc[1:])
                    if dosage_ndc[5] == "0":
                        ndc_aliases.add(
                            dosage_ndc[:5] + dosage_ndc[6:]
                        )
                for ndc_alias in ndc_aliases:
                    dimension_values.setdefault(ndc_alias, dimension)

        merged_dimensions = (
            df["Dimensions"].copy()
            if "Dimensions" in df.columns
            else pd.Series("", index=df.index)
        )
        missing_dimensions = merged_dimensions.isna() | merged_dimensions.astype(
            str
        ).str.strip().isin({"", "nan", "None"})
        for row_index in df.index[missing_dimensions]:
            pdf_ndc = normalize_ndc(df.at[row_index, "NDC/UPC"])
            sap_ndc = normalize_ndc(df.at[row_index, "SAP NDC"])
            for ndc_value in (pdf_ndc, sap_ndc):
                candidates = [ndc_value]
                if len(ndc_value) == 10:
                    candidates.extend((
                        "0" + ndc_value,
                        ndc_value[:5] + "0" + ndc_value[5:]
                    ))
                elif len(ndc_value) == 11:
                    if ndc_value.startswith("0"):
                        candidates.append(ndc_value[1:])
                    if ndc_value[5] == "0":
                        candidates.append(
                            ndc_value[:5] + ndc_value[6:]
                        )
                dimension_match = next(
                    (
                        dimension_values[candidate]
                        for candidate in candidates
                        if candidate in dimension_values
                    ),
                    None
                )
                if dimension_match is not None:
                    merged_dimensions.at[row_index] = dimension_match
                    break
        df["__PARTIAL_DIMENSIONS"] = merged_dimensions
        print(
            "Dosage Dimensions matched for partial quantity:",
            int(
                pd.to_numeric(
                    merged_dimensions, errors="coerce"
                ).notna().sum()
            )
        )
        #FINAL RULE: SHOW DOSAGE ONLY FOR "E"
        if "F/P/E" in df.columns:
            df["Dosage"] = df.apply(
                lambda row: row.get("Dimensions", "")
                if str(row["F/P/E"]).strip().upper() == "E"
                else "",
                axis=1
            )
        # REMOVE ORIGINAL COLUMNS (IMPORTANT)
        df.drop(columns=[
            "NDC_MATCH",
            "Size/dimenssions",
            "Dimensions",
            "Material Description",
            "Sub Brand"
        ], inplace=True, errors="ignore")
        # FINAL COLUMN ORDER (STRICT FORMAT)
        cols = list(df.columns)
        if "Dosage" in cols:
            cols.remove("Dosage")           
            if "EXTENDED COST" in cols:                                              # Insert AFTER EXTENDED COST
                idx = cols.index("EXTENDED COST")
                cols.insert(idx + 1, "Dosage")
            elif "EXTENDED_PRICE" in cols:
                idx = cols.index("EXTENDED_PRICE")
                cols.insert(idx + 1, "Dosage")
        df = df[cols]
    except Exception as e:
        print("Dosage structure failed:", e)
    # FINAL QUANTITY CALCULATION (AFTER DOSAGE MERGE)
    try:
        def calculate_quantity(row):
            def parse_quantity_number(value):
                if value is None or pd.isna(value) or not str(value).strip():
                    return 0.0
                try:
                    return float(
                        str(value)
                        .replace(",", "")
                        .replace("$", "")
                        .strip()
                    )
                except (TypeError, ValueError):
                    return None

            def dosage_dimension_value():
                dimensions = parse_quantity_number(
                    row.get("__PARTIAL_DIMENSIONS", "")
                )
                if dimensions is None or dimensions <= 0:
                    for ndc_value in (
                        row.get("NDC/UPC", ""),
                        row.get("SAP NDC", "")
                    ):
                        ndc_digits = normalize_ndc(ndc_value)
                        ndc_candidates = [ndc_digits]
                        if len(ndc_digits) == 10:
                            ndc_candidates.extend((
                                "0" + ndc_digits,
                                ndc_digits[:5] + "0" + ndc_digits[5:]
                            ))
                        elif len(ndc_digits) == 11:
                            if ndc_digits.startswith("0"):
                                ndc_candidates.append(ndc_digits[1:])
                            if ndc_digits[5] == "0":
                                ndc_candidates.append(
                                    ndc_digits[:5] + ndc_digits[6:]
                                )
                        dimensions = next(
                            (
                                parse_quantity_number(
                                    dimension_values[candidate]
                                )
                                for candidate in ndc_candidates
                                if candidate in dimension_values
                                and parse_quantity_number(
                                    dimension_values[candidate]
                                ) is not None
                            ),
                            None
                        )
                        if dimensions is not None:
                            break
                return (
                    dimensions
                    if dimensions is not None and dimensions > 0
                    else None
                )

            def partial_quantity_from_dimensions(partial):
                partial_text = (
                    ""
                    if partial is None or pd.isna(partial)
                    else str(partial).strip()
                )
                partial_match = re.search(
                    r"\d+(?:\.\d+)?",
                    partial_text
                )
                dimensions = dosage_dimension_value()
                if (
                    partial_match is None
                    or dimensions is None
                    or dimensions <= 0
                ):
                    return None
                partial_value = float(partial_match.group(0))
                if partial_value <= 0:
                    return None
                return partial_value / dimensions

            raw_qty = row.get("QTY", "")
            raw_partial = row.get("PARTIAL", "")
            qty_is_blank = (
                raw_qty is None
                or pd.isna(raw_qty)
                or not str(raw_qty).strip()
            )
            partial_is_blank = (
                raw_partial is None
                or pd.isna(raw_partial)
                or not str(raw_partial).strip()
            )
            if qty_is_blank and partial_is_blank:
                return ""

            qty_val = parse_quantity_number(raw_qty)
            if qty_val is None:
                print(
                    "Quantity could not be parsed for "
                    f"NDC {row.get('NDC/UPC', '')}: {row.get('QTY', '')!r}"
                )
                return ""

            fpe = str(row.get("F/P/E", "") or "").strip().upper()
            partial = row.get("PARTIAL", "")
            partial_value = parse_quantity_number(partial)
            package_size = parse_quantity_number(row.get("SIZE/DSG", ""))
            if partial_value == 0:
                quantity_value = qty_val
            elif (
                partial_value is not None
                and partial_value > 0
                and package_size is None
                and str(row.get("SIZE/DSG", "")).strip()
            ):
                dimensions = dosage_dimension_value()
                if dimensions is None:
                    print(
                        "Dosage Dimensions unavailable for text package size "
                        "and partial NDC "
                        f"{row.get('NDC/UPC', '')}"
                    )
                    return ""
                quantity_value = qty_val + (partial_value / dimensions)
                print(
                    "Quantity calculated as QTY plus PARTIAL / dosage Dimensions: "
                    f"NDC={row.get('NDC/UPC', '')}, "
                    f"Dimensions={dimensions}, "
                    f"QTY={qty_val}, "
                    f"PARTIAL={partial_value}, Quantity={quantity_value}"
                )
            elif fpe == "E":
                dosage_val = parse_quantity_number(row.get("Dosage", ""))
                if dosage_val is None or dosage_val == 0:
                    return ""
                quantity_value = qty_val / dosage_val
            elif fpe == "P":
                partial = row.get("PARTIAL", "")
                partial_text = (
                    ""
                    if partial is None or pd.isna(partial)
                    else str(partial).strip()
                )
                if not partial_text:
                    partial_value = 1.0
                else:
                    is_percentage = "%" in partial_text
                    partial_value = parse_quantity_number(
                        partial_text.replace("%", "")
                    )
                    if partial_value is None:
                        converted_partial = (
                            partial_quantity_from_dimensions(partial)
                        )
                        if converted_partial is None:
                            print(
                                "Text partial quantity could not be converted "
                                "using dosage Dimensions for NDC "
                                f"{row.get('NDC/UPC', '')}: {partial!r}"
                            )
                            return ""
                        quantity_value = qty_val + converted_partial
                    else:
                        if is_percentage or partial_value > 1:
                            partial_value /= 100
                        quantity_value = qty_val * partial_value
                if not partial_text:
                    quantity_value = qty_val * partial_value
            elif fpe in {"", "F"}:
                partial = row.get("PARTIAL", "")
                partial_text = (
                    ""
                    if partial is None or pd.isna(partial)
                    else str(partial).strip()
                )
                if partial_text:
                    partial_value = parse_quantity_number(partial)
                    if partial_value is None:
                        converted_partial = partial_quantity_from_dimensions(
                            partial
                        )
                        if converted_partial is None:
                            print(
                                "Text partial quantity could not be converted "
                                "using dosage Dimensions for NDC "
                                f"{row.get('NDC/UPC', '')}: {partial!r}"
                            )
                            return ""
                        quantity_value = qty_val + converted_partial
                    elif qty_val <= 0:
                        if package_size is not None and package_size > 0:
                            quantity_value = partial_value / package_size
                        else:
                            quantity_value = (
                                partial_quantity_from_dimensions(partial)
                            )
                            if quantity_value is None:
                                print(
                                    "Dosage Dimensions unavailable for text "
                                    "package size and partial NDC "
                                    f"{row.get('NDC/UPC', '')}"
                                )
                                return ""
                    else:
                        quantity_value = qty_val
                else:
                    quantity_value = qty_val
            else:
                return ""
            return round(quantity_value, 4)

        df["Quantity"] = df.apply(calculate_quantity, axis=1)
        if "QTY" in df.columns:
            for column in ("QTY", "Dosage", "SIZE/DSG"):
                if column not in df.columns:
                    continue
                numeric_values = pd.to_numeric(
                    df[column]
                    .astype(str)
                    .str.replace(",", "", regex=False)
                    .str.replace("$", "", regex=False)
                    .str.strip(),
                    errors="coerce"
                )
                valid_values = numeric_values.notna()
                df.loc[valid_values, column] = numeric_values.loc[valid_values]
    except Exception as e:
        print("Quantity calculation failed:", e)
    # CLEAN PRICES (VERY IMPORTANT)
    df["Contract Price"] = pd.to_numeric(df["Contract Price"], errors="coerce")
    df["Standard Price"] = pd.to_numeric(df["Standard Price"], errors="coerce")
    # CUSTOMER COMMENTS (FINAL FIX)
    # Initialize only if not exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    # Apply ONLY where standard is used
    df.loc[
        df["Contract Price"].isna() & df["Standard Price"].notna(),
        "Customer Comments"
    ] = standard_fallback_comment
    # MISSING LOT VALIDATION (NEW RULE)
    df["LOT#"] = df["LOT#"].astype(str).str.strip()
    df.loc[
        (df["LOT#"] == "") | (df["LOT#"].str.lower() == "nan"),
        "Customer Comments"
    ] = "Denied : Missing Lot information"
    df["Unit Price approved by Lifestar"] = df["Unit Price approved by Lifestar"].fillna(
    df["Standard Price"]
    )
    if "Quantity" in df.columns:                                 # Move column after Quantity
        cols = list(df.columns)
        cols.remove("Unit Price approved by Lifestar")
        qty_index = cols.index("Quantity")
        cols.insert(qty_index + 1, "Unit Price approved by Lifestar")
        df = df[cols]
    # AMOUNT APPROVED BY LIFESTAR (NEW COLUMN)
    try:        
        df["Unit Price approved by Lifestar_num"] = pd.to_numeric(                          # Convert to numeric safely
            df["Unit Price approved by Lifestar"], errors="coerce"
        )
        df["Quantity_num"] = pd.to_numeric(
            df["Quantity"], errors="coerce"
        )    
        initial_customer_costs = customer_unit_costs(df)
        df["Amount approved by Lifestar"] = df.apply(
            lambda row: approved_line_amount(
                row["Unit Price approved by Lifestar_num"],
                row["Quantity_num"],
                initial_customer_costs.loc[row.name]
            ),
            axis=1
        )
        df["Amount approved by Lifestar"] = df["Amount approved by Lifestar"].fillna("")                 # Replace NaN with blank     
        df.drop(columns=["Unit Price approved by Lifestar_num", "Quantity_num"], inplace=True)                 # Drop helper columns        
        cols = list(df.columns)                                                         # Move column after Unit Price approved by Lifestar
        cols.remove("Amount approved by Lifestar")
        price_index = cols.index("Unit Price approved by Lifestar")
        cols.insert(price_index + 1, "Amount approved by Lifestar")
        df = df[cols]        
        # DENIED COLUMN (FIXED PROPERLY)
        try:        
            df["UnitPrice_num"] = pd.to_numeric(                                # Convert values safely
                df["Unit Price approved by Lifestar"], errors="coerce"
            )
            df["ExtendedCost_num"] = pd.to_numeric(
                df.get("EXTENDED COST", df.get("EXTENDED_PRICE", "")),
                errors="coerce"
            )
            df["Denied"] = df.apply(
                lambda row: row["ExtendedCost_num"]
                if (pd.isna(row["UnitPrice_num"]) or row["UnitPrice_num"] == 0)
                else 0,
                axis=1
            )        
            df["Denied"] = df["Denied"].fillna("")                                                    # Clean output       
            df.drop(columns=["UnitPrice_num", "ExtendedCost_num"], inplace=True)                      # Drop helper columns          
            cols = list(df.columns)                                                                   # Move column after Amount approved by Lifestar
            cols.remove("Denied")
            amt_index = cols.index("Amount approved by Lifestar")
            cols.insert(amt_index + 1, "Denied")
            df = df[cols]            
            # PRICE VARIANCE COLUMN (NEW)
            try:              
                df["UnitPrice_num"] = pd.to_numeric(                                             # Convert required columns safely
                    df["Unit Price approved by Lifestar"], errors="coerce"
                )               
                df["UnitCost_num"] = customer_unit_costs(df)
                if "EXTENDED COST" in df.columns:                                                # Handle EXTENDED COST / PRICE
                    df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED COST"], errors="coerce")
                elif "EXTENDED_PRICE" in df.columns:
                    df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED_PRICE"], errors="coerce")
                else:
                    df["ExtendedCost_num"] = 0                
                df["AmountApproved_num"] = pd.to_numeric(                                        # Amount Approved
                    df["Amount approved by Lifestar"], errors="coerce"
                )              
                df["Denied_num"] = pd.to_numeric(df["Denied"], errors="coerce").fillna(0)        # Denied
                # MAIN FORMULA
                df["Price Variance"] = df.apply(
                    lambda row: 0
                    if row["UnitPrice_num"] == row["UnitCost_num"]
                    else (
                        (row["ExtendedCost_num"] - row["AmountApproved_num"])
                        if row["Denied_num"] == 0
                        else 0
                    ),
                    axis=1
                )             
                df["Price Variance"] = df["Price Variance"].fillna("")         # Clean output              
                # Explain negative variance when approved pricing exceeds customer cost.
                if "Customer Comments" not in df.columns:
                    df["Customer Comments"] = ""
                customer_cost = df["UnitCost_num"]
                negative_variance = pd.to_numeric(
                    df["Price Variance"], errors="coerce"
                ) < 0
                not_denied = ~df["Customer Comments"].astype(str).str.contains(
                    "Denied", case=False, na=False
                )
                approved_unit_price = pd.to_numeric(
                    df["Unit Price approved by Lifestar"],
                    errors="coerce"
                )
                contract_higher = (
                    negative_variance
                    & not_denied
                    & df["Contract Price"].notna()
                    & (df["Contract Price"] > customer_cost)
                    & (not is_mckesson_customer)
                )
                df.loc[
                    contract_higher,
                    "Customer Comments"
                ] = "Customer Pricing approved as Contract Pricing was Higher"
                apply_customer_price = (
                    negative_variance
                    & not_denied
                    & customer_cost.notna()
                    & (customer_cost < approved_unit_price)
                    & pd.to_numeric(
                        df["Contract Price"], errors="coerce"
                    ).isna()
                    & pd.to_numeric(
                        df["Standard Price"], errors="coerce"
                    ).isna()
                    & (not is_third_party_group)
                    & (not is_mckesson_customer)
                )
                df.loc[
                    apply_customer_price,
                    "Unit Price approved by Lifestar"
                ] = customer_cost[apply_customer_price].map(round_money)
                quantity_for_reprice = pd.to_numeric(
                    df["Quantity"], errors="coerce"
                )

                df.loc[
                    apply_customer_price,
                    "Amount approved by Lifestar"
                ] = pd.Series(
                    [
                        multiply_money(price, quantity)
                        for price, quantity in zip(
                            customer_cost.loc[apply_customer_price],
                            quantity_for_reprice.loc[apply_customer_price]
                        )
                    ],
                    index=df.index[apply_customer_price]
                )

                df.loc[apply_customer_price, "Price Variance"] = 0.0
                df.drop(columns=[                                             # Drop helper columns
                    "UnitPrice_num",
                    "UnitCost_num",
                    "ExtendedCost_num",
                    "AmountApproved_num",
                    "Denied_num"
                ], inplace=True)
                cols = list(df.columns)                                                        # Move column after Denied
                cols.remove("Price Variance")
                denied_index = cols.index("Denied")
                cols.insert(denied_index + 1, "Price Variance")
                df = df[cols]                              
                # ADD EMPTY COLUMN (AFTER PRICE VARIANCE)
                try:
                    if "Customer Comments" not in df.columns:
                        df["Customer Comments"] = ""                        
                    cols = list(df.columns)                                                  # Reorder columns
                    if "Price Variance" in cols:                                             # cols.remove(new_col_name)
                        idx = cols.index("Price Variance")
                    df = df[cols]
                except Exception as e:
                    print("Failed to add empty column:", e)
                # LIFESTAR VS CUSTOMER (NEW COLUMN)
                try:                   
                    df["UnitPrice_num"] = pd.to_numeric(                                       # Convert Unit Price approved by Lifestar
                        df["Unit Price approved by Lifestar"], errors="coerce"  
                    )                 
                    df["UnitCost_num"] = customer_unit_costs(df)
                    # Formula: Lifestar vs Customer = Unit Price approved - Unit Cost
                    df["Lifestar vs Customer"] = (
                        df["UnitPrice_num"] - df["UnitCost_num"]
                    )
                    # Clean output
                    df["Lifestar vs Customer"] = df["Lifestar vs Customer"].fillna("")
                    # Drop helper columns
                    df.drop(columns=["UnitPrice_num", "UnitCost_num"], inplace=True)
                    # Move column after Price Variance
                    cols = list(df.columns)
                    # Remove columns to reinsert in correct order
                    for col in ["Customer Comments", "Lifestar vs Customer"]:
                        if col in cols:
                            cols.remove(col)
                    # Insert in correct sequence
                    if "Price Variance" in cols:
                        idx = cols.index("Price Variance")
                        cols.insert(idx + 1, "Customer Comments")
                        cols.insert(idx + 2, "Lifestar vs Customer")
                    df = df[cols]                  
                    # TOTAL APPROVED VS CLAIMED (NEW COLUMN)
                    try:
                        # Convert Amount Approved
                        df["AmountApproved_num"] = pd.to_numeric(
                            df["Amount approved by Lifestar"], errors="coerce"
                        )
                        # Handle EXTENDED COST (INMAR) / EXTENDED PRICE (PHARMALINK)
                        if "EXTENDED COST" in df.columns:
                            df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED COST"], errors="coerce")
                        elif "EXTENDED_PRICE" in df.columns:
                            df["ExtendedCost_num"] = pd.to_numeric(df["EXTENDED_PRICE"], errors="coerce")
                        else:
                            df["ExtendedCost_num"] = 0
                        # Formula:
                        # Total Approved vs Claimed = Amount Approved - Extended Cost
                        df["Total Approved vs Claimed"] = (
                            df["AmountApproved_num"] - df["ExtendedCost_num"]
                        )
                        # Clean output
                        df["Total Approved vs Claimed"] = df["Total Approved vs Claimed"].fillna("")
                        # Drop helper columns
                        df.drop(columns=["AmountApproved_num", "ExtendedCost_num"], inplace=True)
                        # Move column after Lifestar vs Customer
                        cols = list(df.columns)
                        cols.remove("Total Approved vs Claimed")
                        lvc_index = cols.index("Lifestar vs Customer")
                        cols.insert(lvc_index + 1, "Total Approved vs Claimed")
                        df = df[cols]
                    except Exception as e:
                        print("Total Approved vs Claimed calculation failed:", e)
                except Exception as e:
                    print("Lifestar vs Customer calculation failed:", e)
            except Exception as e:
                print("Price Variance calculation failed:", e)
        except Exception as e:
            print("Denied calculation failed:", e)    
    except Exception as e:
        print("Amount calculation failed:", e)
except Exception as e:
    print("Lookup merge failed:", e)
# SAP EXPIRY DATE (SALES VLOOKUP REPLACEMENT)
try:
    expiry_key_column = next(
        (
            column for column in sales_df.columns
            if normalize_lookup_header(column) in {
                "KEY",
                "NDCANDLOT",
                "NDCLOT",
                "NDCPLUSLOT",
                "SAPNDCLOT"
            }
        ),
        None
    )
    expiry_date_column = next(
        (
            column for column in sales_df.columns
            if normalize_lookup_header(column) in {
                "SAPEXPIRYDATE",
                "EXP",
                "EXPIRY",
                "EXPIRYDATE",
                "EXPIRATIONDATE"
            }
        ),
        None
    )
    if expiry_key_column is None or expiry_date_column is None:
        raise ValueError(
            "Sales_Data.xlsx must contain an NDC+lot key and expiry-date column"
        )

    sales_expiry_lookup = sales_df[
        [expiry_key_column, expiry_date_column]
    ].copy()
    sales_expiry_lookup["NDC_LOT_KEY"] = sales_expiry_lookup[
        expiry_key_column
    ].map(normalize_lookup_header)
    sales_expiry_lookup = sales_expiry_lookup.loc[
        sales_expiry_lookup["NDC_LOT_KEY"].ne("")
    ].drop_duplicates(subset=["NDC_LOT_KEY"], keep="first")
    sales_expiry_map = sales_expiry_lookup.set_index("NDC_LOT_KEY")[
        expiry_date_column
    ].to_dict()
    sales_ndc_lot_keys = set(
        sales_df["key"].map(normalize_lookup_header)
    )

    normalized_lots = df["LOT#"].map(normalize_lookup_header)
    sap_ndc_keys = (
        df["SAP NDC"].map(normalize_ndc) + normalized_lots
    ).map(normalize_lookup_header)
    pdf_ndc_keys = (
        df["NDC/UPC"].map(normalize_ndc) + normalized_lots
    ).map(normalize_lookup_header)
    candidate_match_keys = [sap_ndc_keys, pdf_ndc_keys]
    if "Concatenate" in df.columns:
        candidate_match_keys.insert(
            0,
            df["Concatenate"].map(normalize_lookup_header)
        )

    df["SAP Expiry Date"] = pd.Series(
        pd.NaT,
        index=df.index,
        dtype="datetime64[ns]"
    )
    sales_data_lot_match = pd.Series(False, index=df.index)
    for sales_match_keys in candidate_match_keys:
        sales_data_lot_match |= sales_match_keys.isin(sales_expiry_map)
        candidate_expiry = pd.to_datetime(
            sales_match_keys.map(sales_expiry_map).map(parse_date_value),
            errors="coerce"
        )
        df["SAP Expiry Date"] = df["SAP Expiry Date"].fillna(
            candidate_expiry
        )
    df["SAP Expiry Date"] = (
        df["SAP Expiry Date"]
        .dt.strftime("%m/%d/%Y")
        .fillna("")
    )
    if "SAP Expiry Date" in df.columns:
        # DATE CHECK (SAP vs PDF EXPIRY)
        try:
            # Convert both columns to datetime
            df["SAP_Date"] = pd.to_datetime(df["SAP Expiry Date"], errors="coerce")
            df["PDF_Date"] = pd.to_datetime(df["EXP.DATE"], errors="coerce")
            # Use the SAP lookup expiry in the PDF expiry field when both
            # dates exist but disagree; retain the original SAP lookup value.
            expiry_mismatch = (
                df["SAP_Date"].notna()
                & df["PDF_Date"].notna()
                & df["SAP_Date"].ne(df["PDF_Date"])
            )
            df.loc[expiry_mismatch, "EXP.DATE"] = (
                df.loc[expiry_mismatch, "SAP_Date"]
                .dt.strftime("%m/%d/%Y")
            )
            df.loc[expiry_mismatch, "PDF_Date"] = df.loc[
                expiry_mismatch, "SAP_Date"
            ]
            # Compare dates after reconciling mismatches.
            df["Date Check"] = df["SAP_Date"] == df["PDF_Date"]
            # DATE CHECK VALIDATION → CUSTOMER COMMENTS
            try:
                # Normalize Date Check values (handle TRUE/FALSE/string)
                df["Date Check"] = df["Date Check"].astype(str).str.upper()

                invalid_expiry_mask = (
                    df["Date Check"].eq("FALSE") & ~sales_data_lot_match
                )
                df.loc[
                    invalid_expiry_mask,
                    "Customer Comments"
                ] = "Denied : Invalid Lot"
            except Exception as e:
                print("Date Check Customer Comment failed:", e)
            # Replace NaT comparisons with blank (optional)
            df["Date Check"] = df["Date Check"].fillna("")
            # Drop helper columns
            df.drop(columns=["SAP_Date", "PDF_Date"], inplace=True)
            # Move column after SAP Expiry Date
            cols = list(df.columns)
            cols.remove("Date Check")
            if "SAP Expiry Date" in cols:
                idx = cols.index("SAP Expiry Date")
                cols.insert(idx + 1, "Date Check")
            df = df[cols]
            # FINAL FIX → MISSING LOT & INVALID LOT (MATCHES MANUAL)
            try:
                # Ensure column exists
                if "Customer Comments" not in df.columns:
                    df["Customer Comments"] = ""
                df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
                # Normalize columns (VERY IMPORTANT)
                lot_col = df["LOT#"].astype(str).str.strip().str.upper()
                sap_exp_col = df["SAP Expiry Date"].astype(str).str.strip().str.upper()
                date_check_col = df["Date Check"].astype(str).str.strip().str.upper()
                # Standardize NA values
                sap_exp_col = sap_exp_col.replace(["NAN", "NAT", ""], "#N/A")
                date_check_col = date_check_col.replace(["NAN", "NAT", ""], "#N/A")
                # Base condition → BOTH must be #N/A
                base_condition = (
                    (sap_exp_col == "#N/A") &
                    (date_check_col == "#N/A") &
                    (~sales_data_lot_match)
                )
                # Missing Lot condition
                lot_missing = (
                    (lot_col == "") |
                    (lot_col == "UNKNOWN") |
                    (lot_col == "NAN")
                )
                # Do NOT override existing DENIED comments
                already_denied = df["Customer Comments"].str.contains("Denied", case=False, na=False)
                # CASE 1 → Missing Lot
                df.loc[
                    lot_missing, # & (~already_denied),
                    "Customer Comments"
                ] = "Denied : Missing Lot information"
                # CASE 2 → Invalid Lot
                df.loc[
                    base_condition & (~lot_missing), # & (~already_denied),
                    "Customer Comments"
                ] = "Denied : Invalid Lot"
                invalid_lot_mask = (
                    df["Customer Comments"].eq("Denied : Invalid Lot")
                    & ~sales_data_lot_match
                )
                third_party_missing_sap_ndc = (
                    df["__is_third_party"].fillna(False)
                    & df["SAP NDC"].map(normalize_ndc).eq("")
                )
                third_party_invalid_lot_mask = (
                    invalid_lot_mask & third_party_missing_sap_ndc
                )
                df.loc[
                    third_party_invalid_lot_mask,
                    "Customer Comments"
                ] = "Denied : Invalid Lot"
                invalid_lot_recovery_mask = (
                    invalid_lot_mask & ~third_party_missing_sap_ndc
                )
                sap_ndc_before_update = df["SAP NDC"].map(normalize_ndc)
                book2_product_match_indices = set()
                batch_column = next(
                    (
                        column for column in sales_df_batch_lookup.columns
                        if normalize_lookup_header(column) == "BATCH"
                    ),
                    None
                )
                sales_ndc_column = next(
                    (
                        column for column in sales_df_batch_lookup.columns
                        if "NDC" in normalize_lookup_header(column)
                        and "LOT" not in normalize_lookup_header(column)
                    ),
                    None
                )
                sap_product_column = next(
                    (
                        column for column in book2_df.columns
                        if normalize_lookup_header(column) == "SAPPRODUCTNAME"
                    ),
                    None
                )
                if batch_column and sales_ndc_column:
                    sales_batch_keys = sales_df_batch_lookup[batch_column].map(
                        normalize_lookup_header
                    )
                    for row_index in df.index[invalid_lot_recovery_mask]:
                        batch_key = normalize_lookup_header(df.at[row_index, "LOT#"])
                        if not batch_key:
                            continue
                        sales_matches = sales_df_batch_lookup.loc[
                            sales_batch_keys == batch_key
                        ]
                        sales_ndcs = {
                            normalize_ndc(value)
                            for value in sales_matches[sales_ndc_column]
                            if len(normalize_ndc(value)) in {10, 11}
                        }
                        if not sales_ndcs:
                            continue
                        if len(book2_df.columns) <= 2 or sap_product_column is None:
                            print(
                                f"Book2 Item column C or SAP Product Name unavailable "
                                f"for LOT# {df.at[row_index, 'LOT#']}"
                            )
                            if len(sales_ndcs) == 1:
                                df.at[row_index, "SAP NDC"] = format_ndc(next(iter(sales_ndcs)))
                            continue
                        book2_ndcs = book2_df.iloc[:, 2].map(normalize_ndc)
                        description_words = normalize_product_words(
                            df.at[row_index, "DESCRIPTION"]
                        )
                        book2_description_match = book2_df[sap_product_column].map(
                            lambda product_name: bool(
                                description_words.intersection(
                                    normalize_product_words(product_name)
                                )
                            )
                        )
                        ndc_match = book2_ndcs.isin(sales_ndcs)
                        matching_ndcs = set(
                            book2_ndcs[ndc_match & book2_description_match]
                        ) - {""}
                        if not matching_ndcs:
                            matching_ndcs = set(
                                book2_ndcs[book2_description_match]
                            ) - {""}
                        matching_ndcs = {
                            ndc for ndc in matching_ndcs
                            if len(ndc) in {10, 11}
                        }
                        if len(matching_ndcs) == 1:
                            book2_product_match_indices.add(row_index)
                            df.at[row_index, "SAP NDC"] = format_ndc(
                                next(iter(matching_ndcs))
                            )
                            print(
                                f"Invalid-lot Book2 NDC match: LOT# {df.at[row_index, 'LOT#']}; "
                                f"SAP NDC set to {df.at[row_index, 'SAP NDC']}"
                            )
                        elif not matching_ndcs and len(sales_ndcs) == 1:
                            df.at[row_index, "SAP NDC"] = format_ndc(next(iter(sales_ndcs)))
                            print(
                                f"Book2 NDC not found for LOT# {df.at[row_index, 'LOT#']}; "
                                f"using unique Sales Data NDC {df.at[row_index, 'SAP NDC']}"
                            )
                        else:
                            print(
                                f"AMBIGUOUS: LOT# {df.at[row_index, 'LOT#']}; "
                                f"multiple Book2 or Sales Data NDC matches; SAP NDC unchanged"
                            )
                updated_ndc_mask = df["SAP NDC"].map(normalize_ndc).ne(
                    sap_ndc_before_update
                )
                updated_ndc_indices = df.index[
                    updated_ndc_mask
                    | df.index.isin(book2_product_match_indices)
                ]
                if len(updated_ndc_indices):
                    df.loc[updated_ndc_indices, "Concatenate"] = (
                        df.loc[updated_ndc_indices, "SAP NDC"].astype(str)
                        + df.loc[updated_ndc_indices, "LOT#"].astype(str)
                    )
                    updated_keys = (
                        df.loc[updated_ndc_indices, "Concatenate"]
                        .map(normalize_lookup_header)
                    )
                    updated_expiry_values = updated_keys.map(sales_expiry_map)
                    updated_expiry = pd.to_datetime(
                        updated_expiry_values.map(parse_date_value),
                        errors="coerce"
                    ).dt.strftime("%m/%d/%Y").fillna("")
                    current_expiry = df.loc[
                        updated_ndc_indices, "SAP Expiry Date"
                    ].fillna("").astype(str)
                    df.loc[updated_ndc_indices, "SAP Expiry Date"] = (
                        updated_expiry.where(
                            updated_expiry.ne(""),
                            current_expiry
                        )
                    )
                    sap_dates = pd.to_datetime(
                        df.loc[updated_ndc_indices, "SAP Expiry Date"],
                        errors="coerce"
                    )
                    pdf_dates = pd.to_datetime(
                        df.loc[updated_ndc_indices, "EXP.DATE"],
                        errors="coerce"
                    )
                    expiry_mismatch = (
                        sap_dates.notna()
                        & pdf_dates.notna()
                        & sap_dates.ne(pdf_dates)
                    )
                    mismatch_indices = expiry_mismatch.index[expiry_mismatch]
                    df.loc[mismatch_indices, "EXP.DATE"] = (
                        sap_dates.loc[mismatch_indices]
                        .dt.strftime("%m/%d/%Y")
                    )
                    pdf_dates.loc[mismatch_indices] = sap_dates.loc[
                        mismatch_indices
                    ]
                    df.loc[updated_ndc_indices, "Date Check"] = (
                        sap_dates.eq(pdf_dates).astype(str).str.upper()
                    )
                    updated_sales_data_lot_match = updated_keys.isin(
                        sales_ndc_lot_keys
                    )

                    updated_ndcs = df.loc[updated_ndc_indices, "SAP NDC"].map(
                        normalize_ndc
                    )
                    dosage_map = (
                        dosage_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        )
                        .set_index("NDC_MATCH")["Dimensions"]
                        .to_dict()
                    )
                    updated_dosages = updated_ndcs.map(dosage_map)
                    is_each_row = (
                        df.loc[updated_ndc_indices, "F/P/E"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .eq("E")
                    )
                    df.loc[updated_ndc_indices, "Dosage"] = (
                        updated_dosages.where(is_each_row, "").fillna("")
                    )
                    df.loc[updated_ndc_indices, "Quantity"] = df.loc[
                        updated_ndc_indices
                    ].apply(calculate_quantity, axis=1)
                    contract_price_map = (
                        filtered_lookup_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        ).set_index("NDC_MATCH")["Price"].to_dict()
                    )
                    standard_price_map = (
                        standard_df.drop_duplicates(
                            subset=["NDC_MATCH"], keep="first"
                        ).set_index("NDC_MATCH")["Standard Price"].to_dict()
                    )
                    contract_prices = pd.to_numeric(
                        updated_ndcs.map(contract_price_map), errors="coerce"
                    )
                    standard_prices = pd.to_numeric(
                        updated_ndcs.map(
                            lambda value: lookup_standard_price(
                                value, standard_price_map
                            )
                        ),
                        errors="coerce"
                    )
                    approved_prices = contract_prices.combine_first(standard_prices)
                    customer_costs = customer_unit_costs(df).loc[
                        updated_ndc_indices
                    ]
                    no_reference_price = (
                        contract_prices.isna() & standard_prices.isna()
                    )
                    df.loc[updated_ndc_indices, "Contract Price"] = contract_prices
                    df.loc[updated_ndc_indices, "Standard Price"] = standard_prices
                    df.loc[
                        updated_ndc_indices,
                        "Unit Price approved by Lifestar"
                    ] = approved_prices

                    default_pricing_name = get_contract_pricing_comment(
                        pricing_value,
                        group_value
                    )
                    recalculated_comments = pd.Series(
                        default_pricing_name,
                        index=updated_ndcs.index
                    )
                    recalculated_comments.loc[contract_prices.isna() & standard_prices.notna()] = (
                        standard_fallback_comment
                    )
                  
                    book2_product_matched = pd.Series(
                        updated_ndc_indices.isin(book2_product_match_indices),
                        index=updated_ndc_indices
                    )
                    invalid_lot_after_update = (
                        df.loc[updated_ndc_indices, "Date Check"].eq("FALSE")
                        & ~book2_product_matched
                        & ~updated_sales_data_lot_match
                    )
                    recalculated_comments.loc[invalid_lot_after_update] = (
                        "Denied : Invalid Lot"
                    )
                    recalculated_comments.loc[
                        df.loc[updated_ndc_indices, "LOT#"]
                        .astype(str).str.strip().str.upper().isin(["", "NAN", "UNKNOWN"])
                    ] = "Denied : Missing Lot information"
                    df.loc[updated_ndc_indices, "Customer Comments"] = (
                        recalculated_comments
                    )

                    quantities = pd.to_numeric(
                        df.loc[updated_ndc_indices, "Quantity"], errors="coerce"
                    )
                    claimed_column = (
                        "EXTENDED COST"
                        if "EXTENDED COST" in df.columns
                        else "EXTENDED_PRICE"
                    )
                    claimed_amounts = pd.to_numeric(
                        df.loc[updated_ndc_indices, claimed_column]
                        .astype(str).str.replace(r"[$,]", "", regex=True),
                        errors="coerce"
                    )
                    approved_amounts = pd.Series(
                        [
                            multiply_money(price, quantity)
                            for price, quantity in zip(
                                approved_prices, quantities
                            )
                        ],
                        index=updated_ndc_indices
                    )
                    df.loc[updated_ndc_indices, "Amount approved by Lifestar"] = (
                        approved_amounts.fillna("")
                    )
                    denied_amounts = claimed_amounts.where(
                        approved_prices.isna() | approved_prices.eq(0), 0
                    )
                    df.loc[updated_ndc_indices, "Denied"] = denied_amounts.fillna("")
                    price_variances = (claimed_amounts - approved_amounts).where(
                        approved_prices.ne(customer_costs), 0
                    ).where(denied_amounts.eq(0), 0)
                    df.loc[updated_ndc_indices, "Price Variance"] = (
                        price_variances.fillna("")
                    )
                    df.loc[updated_ndc_indices, "Lifestar vs Customer"] = (
                        approved_prices - customer_costs
                    ).fillna("")
                    df.loc[updated_ndc_indices, "Total Approved vs Claimed"] = (
                        approved_amounts - claimed_amounts
                    ).fillna("")
            except Exception as e:
                print("Final Missing/Invalid Lot logic failed:", e)            
        except Exception as e:
           print("Date Check failed:", e)                        
        # 6 MONTH & 12 MONTH EXPIRY CHECK (FINAL CORRECT LOGIC)
        try:
            inv_date_obj = parse_date_value(invoice_date)
            def calculate_expiry(row):
                if pd.isna(inv_date_obj):
                    return pd.Series([None, None])

                sap_exp_date = parse_date_value(row.get("SAP Expiry Date"))
                six_value = (
                    (
                        inv_date_obj + timedelta(days=180) - sap_exp_date
                    ).days
                    if not pd.isna(sap_exp_date)
                    else None
                )

                twelve_value = (
                    -(
                        sap_exp_date - (inv_date_obj - timedelta(days=365))
                    ).days
                    if not pd.isna(sap_exp_date)
                    else None
                )
                return pd.Series([six_value, twelve_value])
            df[[
                "6 Months Expiry Check (this should be positive)",
                "12 months Expiry Check (this should be negative)"
            ]] = df.apply(calculate_expiry, axis=1)
        except Exception as e:
            print("Expiry calculation failed:", e)
    # APPLY EXPIRY-BASED DENIED COMMENTS (NO CHANGE TO EXISTING)
    try:
        # Ensure column exists
        if "Customer Comments" not in df.columns:
            df["Customer Comments"] = ""
        df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
        six_col = "6 Months Expiry Check (this should be positive)"
        twelve_col = "12 months Expiry Check (this should be negative)"
        # Convert safely (in case of mixed types)
        df[six_col] = pd.to_numeric(df[six_col], errors="coerce")
        df[twelve_col] = pd.to_numeric(df[twelve_col], errors="coerce")
        # Conditions
        mask_6_negative = df[six_col] < 0
        mask_12_positive = df[twelve_col] > 0
        # Do NOT overwrite already denied comments
        already_denied = df["Customer Comments"].str.contains("Denied", case=False, na=False)
        # Apply 6 month rule
        df.loc[
            mask_6_negative & (~already_denied),
            "Customer Comments"
        ] = "Denied : Outside of Return Policy - more than 6 months to expiry date"        
        # Apply 12 month rule
        df.loc[
            mask_12_positive & (~already_denied),
            "Customer Comments"
        ] = (
            "Denied:Outside of Return Policy - more than 12 month expired"
            if is_third_party_group
            else "Denied : Outside of Return Policy - more than 12 month expired date"
        )
    except Exception as e:
        print("Expiry comment logic failed:", e)    
    # GENERAL SALES VERIFICATION (CORRECT GROUPING FROM SALES)
    try:
        # TRUE SALES GROUPING (NO LOSS)
        sales_df_gsv = sales_df.copy()
        # normalize
        def normalize_key(val):
            return re.sub(r'[^A-Z0-9]', '', str(val).upper())
        sales_df_gsv["FINAL_KEY"] = (
            sales_df_gsv["key"]
            .astype(str)
            .str.strip()
            .apply(normalize_key)
        )
        # Clean qty
        sales_df_gsv["QTY"] = pd.to_numeric(
            sales_df_gsv["QTY"], errors="coerce"
        ).fillna(0)
        # ACTUAL GROUPING
        sales_grouped = (
            sales_df_gsv.groupby("FINAL_KEY", as_index=False)["QTY"]
            .sum()
        )
        # Convert to dictionary
        sales_map = dict(zip(sales_grouped["FINAL_KEY"], sales_grouped["QTY"]))
        # BUILD PDF KEY (NDC + LOT)
        df["NDC/UPC"] = df["NDC/UPC"].astype(str).str.strip()
        df["LOT#"] = df["LOT#"].astype(str).str.strip()
        df["Concatenate"] = df["SAP NDC"] + df["LOT#"]
        df["Concatenate"] = (
            df["Concatenate"]
            .astype(str)
            .str.replace(r'\s+', '', regex=True)
            .str.replace('\xa0', '', regex=False)
            .str.strip()
            # .apply(normalize_key)
        )
        df["MATCH_KEY"] = (
            df["Concatenate"]
            .astype(str)
            .apply(lambda x: re.sub(r'[^A-Z0-9]', '', x.upper()))
        )
        # MAP GROUPED SALES QTY → PDF
        df["General Sales Verification"] = (
            df["MATCH_KEY"].map(sales_map).fillna(0)
        )
        if not general_sales_lookup_ready:
            df["General Sales Verification"] = ""
        # FIX DISPLAY (SHOW ONLY ONCE PER GROUP)
        df["General Sales Verification"] = df.groupby("Concatenate")[
            "General Sales Verification"
        ].transform(lambda x: [x.iloc[0]] + [""] * (len(x) - 1))
        # POSITION COLUMN
        cols = list(df.columns)
        cols.remove("General Sales Verification")
        if "Date Check" in cols:
            idx = cols.index("Date Check")
            cols.insert(idx + 1, "General Sales Verification")
        df = df[cols]        
        # CUSTOMER SPECIFIC SALES VERIFICATION
        try:
            detected_customer = sales_check_customer
            print(f"Detected Customer : {detected_customer}")
            customer_config = CUSTOMER_CONFIG.get(detected_customer)
            if (
                customer_config is not None
                and detected_customer != "GENERAL"
                and include_customer_sales_verification
            ):
                source_df = customer_config["sales_df"]
                column_name = customer_config["sales_column"]
                if source_df is not None and not source_df.empty:
                    temp_df = source_df.copy()
                    def normalize_key(val):
                        return re.sub(
                            r'[^A-Z0-9]',
                            '',
                            str(val).upper()
                        )

                    temp_df["FINAL_KEY"] = (
                        temp_df["key"]
                        .astype(str)
                        .str.strip()
                        .apply(normalize_key)
                    )
                    qty_col = None
                    for col in temp_df.columns:
                        if "qty" in col.lower():
                            qty_col = col
                            break
                    if qty_col:
                        temp_df[qty_col] = pd.to_numeric(
                            temp_df[qty_col],
                            errors="coerce"
                        ).fillna(0)
                        grouped_sales = (
                            temp_df.groupby(
                                "FINAL_KEY",
                                as_index=False
                            )[qty_col]
                            .sum()
                        )
                        sales_map = dict(
                            zip(
                                grouped_sales["FINAL_KEY"],
                                grouped_sales[qty_col]
                            )
                        )
                        customer_sales_values = (
                            df["MATCH_KEY"]
                            .map(sales_map)
                            .fillna(0)
                        )
                        is_cvs_customer = bool(
                            re.search(
                                r"\bCVS\b",
                                customer_detection_text,
                                re.IGNORECASE
                            )
                        )
                        if (
                            detected_customer == "CARDINAL"
                            and is_cvs_customer
                        ):
                            cuso_column = next(
                                (
                                    col for col in sales_df.columns
                                    if re.sub(
                                        r"[^A-Z0-9]",
                                        "",
                                        str(col).upper()
                                    ) == "CUSO"
                                ),
                                None
                            )
                            general_qty_column = next(
                                (
                                    col for col in sales_df.columns
                                    if "qty" in str(col).lower()
                                ),
                                None
                            )
                            if (
                                cuso_column is not None
                                and general_qty_column is not None
                                and "key" in sales_df.columns
                            ):
                                cvs_sales = sales_df.loc[
                                    sales_df[cuso_column]
                                    .astype(str)
                                    .str.contains(
                                        "CVS",
                                        case=False,
                                        na=False,
                                        regex=False
                                    )
                                ].copy()
                                cvs_sales["FINAL_KEY"] = (
                                    cvs_sales["key"]
                                    .astype(str)
                                    .str.strip()
                                    .apply(normalize_key)
                                )
                                cvs_sales[general_qty_column] = pd.to_numeric(
                                    cvs_sales[general_qty_column],
                                    errors="coerce"
                                ).fillna(0)
                                cvs_grouped_sales = cvs_sales.groupby(
                                    "FINAL_KEY",
                                    as_index=False
                                )[general_qty_column].sum()
                                cvs_sales_map = dict(zip(
                                    cvs_grouped_sales["FINAL_KEY"],
                                    cvs_grouped_sales[general_qty_column]
                                ))
                                cvs_fallback_values = (
                                    df["MATCH_KEY"]
                                    .map(cvs_sales_map)
                                    .fillna(0)
                                )
                                use_cvs_fallback = (
                                    pd.to_numeric(
                                        customer_sales_values,
                                        errors="coerce"
                                    ).fillna(0).eq(0)
                                    & cvs_fallback_values.gt(0)
                                )
                                customer_sales_values = (
                                    customer_sales_values.mask(
                                        use_cvs_fallback,
                                        cvs_fallback_values
                                    )
                                )
                        df[column_name] = customer_sales_values
                        # SHOW ONLY FIRST DUPLICATE
                        df[column_name] = (
                            df.groupby("Concatenate")[column_name]
                            .transform(
                                lambda x: [x.iloc[0]] + [""] * (len(x) - 1)
                            )
                        )
                        cols = list(df.columns)
                        if column_name in cols:
                            cols.remove(column_name)
                        if "General Sales Verification" in cols:
                            idx = cols.index(
                                "General Sales Verification"
                            )
                            cols.insert(idx + 1, column_name)
                        else:
                            cols.append(column_name)
                        df = df[cols]
                        print(f"{column_name} added successfully")
                    else:
                        print(f"Qty column missing in {column_name}")
                else:
                    print(f"{column_name} source empty")
            else:
                print("No customer specific sales verification needed")
        except Exception as e:
            print("Customer sales verification failed:", e)
        # SHORT DATED SALES (OTB)  ALWAYS RUNS NOW
        try:
            otb_df_copy = otb_df.copy()
            def normalize_key(val):
                return re.sub(r'[^A-Z0-9]', '', str(val).upper())
            # Build key
            otb_df_copy["FINAL_KEY"] = (
                otb_df_copy["key"]
                .astype(str)
                .str.strip()
                .apply(normalize_key)
            )
            # Clean qty
            otb_df_copy["Qty"] = pd.to_numeric(
                otb_df_copy["Qty"], errors="coerce"
            ).fillna(0)
            # Group
            otb_grouped = (
                otb_df_copy.groupby("FINAL_KEY", as_index=False)["Qty"]
                .sum()
            )
            # Map
            otb_map = dict(zip(otb_grouped["FINAL_KEY"], otb_grouped["Qty"]))
            # Apply
            df["OTB Sales"] = (
                df["MATCH_KEY"].map(otb_map).fillna(0)
            )
            df["OTB Sales"] = df.groupby("Concatenate")[
                "OTB Sales"
            ].transform(lambda x: x.max())
            customer_sales_columns = {
                "MCKESSON": "Mckesson Sales Verification",
                "CENCORA": "Cencora Sales Verification",
                "CARDINAL": "Cardinal Sales Verification",
            }
            customer_sales_column = customer_sales_columns.get(
                str(sales_type).strip().upper(),
                "General Sales Verification"
            )
            if (
                not is_third_party_group
                and
                customer_sales_column in df.columns
                and "Customer Comments" in df.columns
            ):
                detected_customer_key = normalize_key(sales_type)
                if otb_sold_to_column is None:
                    print(
                        "OTB customer-specific denial check skipped: "
                        "Sold To Party Desc column is missing"
                    )
                elif detected_customer_key in {"MCKESSON", "CENCORA", "CARDINAL"}:
                    sold_to_matches = otb_df_copy[
                        otb_df_copy[otb_sold_to_column]
                        .astype(str)
                        .apply(normalize_key)
                        .str.contains(
                            re.escape(detected_customer_key),
                            na=False,
                            regex=True
                        )
                    ]
                    if sold_to_matches.empty:
                        print(
                            "OTB customer-specific denial check skipped: "
                            f"no Sold To Party Desc rows matched {sales_type}"
                        )
                    else:
                        customer_otb_grouped = (
                            sold_to_matches
                            .groupby("FINAL_KEY", as_index=False)["Qty"]
                            .sum()
                        )
                        customer_otb_map = dict(zip(
                            customer_otb_grouped["FINAL_KEY"],
                            customer_otb_grouped["Qty"]
                        ))
                        customer_otb_qty = (
                            df["MATCH_KEY"].map(customer_otb_map).fillna(0)
                        )
                        customer_otb_qty = customer_otb_qty.groupby(
                            df["Concatenate"]
                        ).transform("max")
                        customer_sales_qty = pd.to_numeric(
                            df[customer_sales_column],
                            errors="coerce"
                        ).groupby(df["Concatenate"]).transform("max")
                        otb_to_customer_sales = customer_otb_qty.div(
                            customer_sales_qty.where(customer_sales_qty.gt(0))
                        )
                        short_dated_no_return = (
                            df["NDC/UPC"].astype(str).str.match(
                                NDC_PRODUCT_PATTERN,
                                case=False
                            )
                            & customer_otb_qty.gt(0)
                            & customer_sales_qty.gt(0)
                            & otb_to_customer_sales.gt(0.60)
                            & ~df["Customer Comments"].astype(str).str.contains(
                                "Denied",
                                case=False,
                                na=False
                            )
                        )
                        df.loc[
                            short_dated_no_return,
                            "Customer Comments"
                        ] = short_dated_no_return_comment
                        print(
                            "Short-dated customer-matched OTB no-return denials:",
                            int(short_dated_no_return.sum())
                        )
            elif is_third_party_group and "Customer Comments" in df.columns:
                third_party_otb_denial = (
                    df["NDC/UPC"].astype(str).str.match(
                        NDC_PRODUCT_PATTERN,
                        case=False
                    )
                    & pd.to_numeric(
                        df["OTB Sales"], errors="coerce"
                    ).fillna(0).gt(0)
                )
                df.loc[
                    third_party_otb_denial,
                    "Customer Comments"
                ] = short_dated_no_return_comment
                print(
                    "Third-party OTB no-return denials:",
                    int(third_party_otb_denial.sum())
                )
            # POSITION FIX (dynamic placement)
            cols = list(df.columns)
            cols.remove("OTB Sales")
            if sales_type == "MCKESSON" and "Mckesson Sales Verification" in cols:
                idx = cols.index("Mckesson Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            elif sales_type == "CENCORA" and "Cencora Sales Verification" in cols:
                idx = cols.index("Cencora Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            elif "General Sales Verification" in cols:
                idx = cols.index("General Sales Verification")
                cols.insert(idx + 1, "OTB Sales")
            df = df[cols]
        except Exception as e:
            print("OTB Sales failed:", e)
            # COLD STORAGE (NDC BASED VLOOKUP)
            # try:
                # cold_df_copy = cold_df.copy()
                # # Clean PDF NDC
                # df["NDC_MATCH"] = df["NDC/UPC"].astype(str).str.strip()
                # # Detect value column (auto)
                # value_col = None
                # for col in cold_df_copy.columns:
                #     if col != "NDC_MATCH":
                #         value_col = col
                #         break
                # if not value_col:
                #     print("No value column found in Cold Storage file")
                #     df["Cold Storage"] = ""
                # else:
                #     # Convert to numeric if needed
                #     cold_df_copy[value_col] = pd.to_numeric(
                #         cold_df_copy[value_col], errors="coerce"
                #     ).fillna(0)
                #     # Create mapping (NDC → value)
                #     cold_map = dict(zip(
                #         cold_df_copy["NDC_MATCH"],
                #         cold_df_copy[value_col]
                #     ))
                #     # Apply mapping
                #     df["Cold Storage"] = df["NDC_MATCH"].map(cold_map).fillna("")
                # POSITION COLUMN (AFTER SHORT DATED)
        #         cols = list(df.columns)
        #         if "Cold Storage" in cols:
        #             cols.remove("Cold Storage")
        #             if "OTB Sales" in cols:
        #                 idx = cols.index("OTB Sales")
        #                 cols.insert(idx + 1, "Cold Storage")
        #             else:
        #                 cols.append("Cold Storage")
        #             df = df[cols]
        #     except Exception as e:
        #         print(" Cold Storage failed:", e)
        #         # POSITION COLUMN (AFTER SHORT DATED)
        #         cols = list(df.columns)
        #         if "Cold Storage" in cols:
        #             cols.remove("Cold Storage")
        #             if "OTB Sales" in cols:
        #                 idx = cols.index("OTB Sales")
        #                 cols.insert(idx + 1, "Cold Storage")
        #             else:
        #                 cols.append("Cold Storage")
        #             df = df[cols]
        #     except Exception as e:
        #         print("Cold Storage failed:", e)                         
        # except Exception as e:
        #     print("McKesson Sales Verification failed    :", e)
    except Exception as e:
        print("GSV failed:", e)      
        # COLUMN POSITION (AFTER DATE CHECK)
        cols = list(df.columns)
        if "General Sales Verification" in cols:
            cols.remove("General Sales Verification")
            if "Date Check" in cols:
                idx = cols.index("Date Check")
                cols.insert(idx + 1, "General Sales Verification")
        df = df[cols]
    except Exception as e:
        print("General Sales Verification failed:", e)           
        # COLUMN POSITION (VERY IMPORTANT - YOUR REQUIRED STRUCTURE)
        if "SAP Expiry Date" in cols:
            cols.remove("SAP Expiry Date")
            # Place AFTER Concatenate (as per your requirement)
            if "Concatenate" in cols:
                idx = cols.index("Concatenate")
                cols.insert(idx + 1, "SAP Expiry Date")
        df = df[cols]
except Exception as e:
    print("SAP Expiry merge failed:", e)    
# Preserve repeated invoice lines, even when all parsed fields are identical.
try:
    df["NDC/UPC"] = df["NDC/UPC"].astype(str).str.strip()
    df["LOT#"] = df["LOT#"].astype(str).str.strip()
    df["EXP.DATE"] = df["EXP.DATE"].astype(str).str.strip()
except Exception as e:
    print("Parsed invoice row normalization failed:", e)
# FINAL SAFE GSV FIX (AFTER ALL OPERATIONS)
try:
    # Step 1: Capture correct values BEFORE fixing
    gsv_map = (
        df[df["General Sales Verification"] != 0]
        .groupby("Concatenate")["General Sales Verification"]
        .first()
        .to_dict()
    )
    # Step 2: Fill missing/blank rows using map
    df["General Sales Verification"] = df.apply(
        lambda row: gsv_map.get(row["Concatenate"], row["General Sales Verification"]),
        axis=1
    )
except Exception as e:
    print("Final GSV fix failed:", e)    
# FINAL FIX FOR CENCORA + SHORT DATED (DUPLICATES)
try:
    # for col in ["Cencora Sales Verification", "Short dated Sales"]:
    for col in ["Cencora Sales Verification", "OTB Sales", "Cold Storage"]:
        if col in df.columns:
            df[col] = df.groupby("Concatenate")[col].transform(lambda x: x.max())
except Exception as e:
    print("Final duplicate fix failed:", e)
# FINAL COLUMN ORDER FIX
try:
    cols = list(df.columns)
    def move_after(target, reference):
        if target in cols and reference in cols:
            cols.remove(target)
            idx = cols.index(reference)
            cols.insert(idx + 1, target)
    move_after("6 Months Expiry Check (this should be positive)", "Date Check")
    move_after("12 months Expiry Check (this should be negative)",
               "6 Months Expiry Check (this should be positive)")
    move_after("General Sales Verification",
               "12 months Expiry Check (this should be negative)")
    df = df[cols]
except Exception as e:
    print("Column reorder failed:", e)    
# FILL SAME VALUES FOR SAME NDC + LOT (FINAL FIX)
try:
    group_key = "Concatenate"
    # Columns you want to propagate (add/remove if needed)
    cols_to_fill = [
        "General Sales Verification",
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification",
        "OTB Sales",
        "Cold Storage",
        "SAP Expiry Date",
        "Date Check",
        "6 Months Expiry Check (this should be positive)",
        "12 months Expiry Check (this should be negative)"
    ]
    for col in cols_to_fill:
        if col in df.columns:
            df[col] = df.groupby(group_key)[col].transform(
                lambda x: x.ffill().bfill()
            )
except Exception as e:
    print("Final duplicate fill fix failed:", e)
# FINAL FILTER → KEEP ONLY ORIGINAL PDF ROWS
before = len(df)
df["PDF_ROW_ID"] = pd.to_numeric(df["PDF_ROW_ID"], errors="coerce")
df = df.sort_values("PDF_ROW_ID").drop_duplicates(subset=["PDF_ROW_ID"], keep="first")
after = len(df)
# SAVE ALWAYS (WITH HEADER METADATA)
df.drop(columns=["SOURCE_PDF", "VENDOR"], errors="ignore", inplace=True)
df.drop(columns=["MATCH_KEY"], inplace=True, errors="ignore")
df.drop(columns=["PDF_ROW_ID"], inplace=True, errors="ignore")
df.drop(columns=["Prefix","Group"], inplace=True, errors="ignore")
df.drop(columns=["__is_third_party"], errors="ignore", inplace=True)

# Sales data may not contain an expiry match for every vendor or invoice.
if "SAP Expiry Date" not in df.columns:
    df["SAP Expiry Date"] = ""
df["SAP Expiry Date"] = pd.to_datetime(
    df["SAP Expiry Date"], errors="coerce"
).dt.strftime("%m/%d/%Y")
# COLD STORAGE (EXACT NDC MATCH - NO FORMAT CHANGE)
try:
    # cold_df_copy = cold_df.copy()
    # cold_ndc_set = set(cold_df_copy["NDC_MATCH"])
    # df["NDC_MATCH"] = df["SAP NDC"].apply(normalize_ndc)
    # cold_match = df["NDC_MATCH"].ne("") & df["NDC_MATCH"].isin(cold_ndc_set)
    # df["Cold Storage"] = "NA"
    # df.loc[cold_match, "Cold Storage"] = df.loc[cold_match, "SAP NDC"]
    # POSITION COLUMN (AFTER SHORT DATED)
    cols = list(df.columns)
    if "Cold Storage" in cols:
        cols.remove("Cold Storage")
        if "OTB Sales" in cols:
            idx = cols.index("OTB Sales")
            cols.insert(idx + 1, "Cold Storage")
        else:
            cols.append("Cold Storage")
        df = df[cols]
    # Cleanup
    df.drop(columns=["NDC_MATCH"], inplace=True, errors="ignore")
except Exception as e:
    print("Cold Storage failed:", e)
# FINAL SALES COLUMN ORDER FIX (DYNAMIC & CLEAN)
try:
    cols = list(df.columns)
    def move_after(target, reference):
        if target in cols and reference in cols:
            cols.remove(target)
            idx = cols.index(reference)
            cols.insert(idx + 1, target)
    # Step 1: Ensure General Sales Verification is base
    base_col = "General Sales Verification"
    # Step 2: Move all sales columns AFTER General Sales Verification
    sales_columns = [
        "Mckesson Sales Verification",
        "Cencora Sales Verification",
        "Cardinal Sales Verification"
    ]
    last_ref = base_col
    for col in sales_columns:
        if col in cols:
            move_after(col, last_ref)
            last_ref = col  # chain placement
    # Step 3: Move Short dated after last sales column
    if "OTB Sales" in cols:
        move_after("OTB Sales", last_ref)
        last_ref = "OTB Sales"
    # Step 4: Move Cold Storage after Short dated
    if "Cold Storage" in cols:
        move_after("Cold Storage", last_ref)
    # Apply final order
    df = df[cols]
except Exception as e:
    print("Final Sales Column reorder failed:", e)
    df = df[
    df["NDC/UPC"].notna() &
    (df["NDC/UPC"].astype(str).str.strip() != "") &
    (df["NDC/UPC"].astype(str).str.contains("Standard pricing", case=False))
    ]
# SAFE SALES COLUMN NUMERIC CONVERSION
sales_columns = [
    "General Sales Verification",
    "Mckesson Sales Verification",
    "Cencora Sales Verification",
    "Cardinal Sales Verification"
]
for col in sales_columns:
    if col in df.columns:
        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        ).fillna(0)
# FIX → DUPLICATE SALES VALUES (MCKESSON / CENCORA / CARDINAL)
try:
    # ONLY use columns that actually exist
    sales_cols = [
        col for col in [
            "Mckesson Sales Verification",
            "Cencora Sales Verification",
            "Cardinal Sales Verification"
        ] if col in df.columns
    ]
    if "Concatenate" in df.columns and sales_cols:
        # CORE FIX → propagate SAME value across duplicates
        for col in sales_cols:
            df[col] = df.groupby("Concatenate")[col].transform(
                lambda x: x.replace(0, pd.NA).ffill().bfill()
            )
        # Fill remaining NA with 0
        df[sales_cols] = df[sales_cols].fillna(0)
except Exception as e:
    print("Sales duplicate fix failed:", e) 
# FORCE FLOAT TYPES
force_float_cols = [
    "EXTENDED COST",
    "Denied",
    "Amount approved by Lifestar",
    "Price Variance",
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Unit Price approved by Lifestar"
]
for col in force_float_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(
            df[col]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0).astype(float)
        df[col] = df[col].map(round_money)
# Recover invalid-lot comments when the current SAP NDC+lot exists in sales.
try:
    current_sap_lot_keys = (
        df["SAP NDC"].astype(str)
        + df["LOT#"].astype(str)
    ).map(normalize_lookup_header)
    invalid_lot_comments = df["Customer Comments"].astype(str).str.strip().str.casefold().eq(
        "denied : invalid lot"
    )
    recovered_invalid_lot = (
        invalid_lot_comments
        & current_sap_lot_keys.isin(sales_ndc_lot_keys)
    )
    if recovered_invalid_lot.any():
        recovered_ndcs = df.loc[
            recovered_invalid_lot, "SAP NDC"
        ].map(normalize_ndc)
        recovered_contract_prices = pd.to_numeric(
            recovered_ndcs.map(
                lambda value: lookup_ndc_price(value, contract_price_map)
            ),
            errors="coerce"
        ).map(round_money)
        recovered_standard_prices = pd.to_numeric(
            recovered_ndcs.map(
                lambda value: lookup_standard_price(value, standard_price_map)
            ),
            errors="coerce"
        ).map(round_money)
        df.loc[recovered_invalid_lot, "Contract Price"] = recovered_contract_prices
        df.loc[recovered_invalid_lot, "Standard Price"] = recovered_standard_prices
        df.loc[
            recovered_invalid_lot, "Unit Price approved by Lifestar"
        ] = recovered_contract_prices.combine_first(recovered_standard_prices)

        recovered_comments = pd.Series(
            "",
            index=recovered_ndcs.index
        )
        recovered_comments.loc[recovered_contract_prices.notna()] = (
            default_contract_pricing_name
        )
        recovered_comments.loc[
            recovered_contract_prices.isna() & recovered_standard_prices.notna()
        ] = standard_fallback_comment
        if not prefix_in_list:
            recovered_comments[:] = "Standard pricing given"
        df.loc[recovered_invalid_lot, "Customer Comments"] = recovered_comments
        if "Denied" in df.columns:
            df.loc[recovered_invalid_lot, "Denied"] = 0.0
except Exception as e:
    print("Sales-matched invalid-lot recovery failed:", e)
# Rows with an NDC and lot but no SAP expiry date from Sales Data are invalid.
missing_sales_expiry_rows = pd.Series(False, index=df.index)
try:
    has_sap_ndc = df["SAP NDC"].map(normalize_ndc).ne("")
    has_lot = ~df["LOT#"].astype(str).str.strip().str.upper().isin(
        ["", "NAN", "UNKNOWN"]
    )
    sap_expiry_values = (
        df["SAP Expiry Date"].astype(str).str.strip().str.upper()
    )
    missing_sap_expiry = (
        df["SAP Expiry Date"].isna()
        | sap_expiry_values.isin(["", "NAN", "NAT", "NONE", "#N/A", "N/A"])
    )
    missing_sales_expiry_rows = (
        has_sap_ndc
        & has_lot
        & missing_sap_expiry
    )
    df.loc[
        missing_sales_expiry_rows,
        "Customer Comments"
    ] = "Denied:Invalid Lot"
    print(
        "Rows with NDC+lot and missing Sales Data SAP expiry:",
        int(missing_sales_expiry_rows.sum())
    )
except Exception as e:
    print("Sales Data lot denial failed:", e)
# HANDLE DENIED NDC LOGIC
try:
    calc_columns = [
        "EXTENDED COST",
        "Denied",
        "Amount approved by Lifestar",
        "Price Variance",
        "Lifestar vs Customer",
        "Total Approved vs Claimed",
        "Unit Price approved by Lifestar"
    ]
    for col in calc_columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0)
    # Detect denied rows
    denied_mask = (
        df["Customer Comments"]
        .astype(str)
        .str.contains("Denied", case=False, na=False)
    )
    # Claimed Amount
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if claimed_column:
        claimed_amount = pd.to_numeric(
            df.loc[denied_mask, claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0)
    else:
        claimed_amount = pd.Series(
            0.0,
            index=df.index[denied_mask]
        )
    # Apply denied logic
    df.loc[denied_mask, "Unit Price approved by Lifestar"] = 0.0
    # Amount approved = 0
    df.loc[denied_mask, "Amount approved by Lifestar"] = 0.0
    # Denied = Full claimed amount
    df.loc[denied_mask, "Denied"] = claimed_amount
    # Price Variance = 0
    df.loc[denied_mask, "Price Variance"] = 0.0
    # Lifestar vs Customer
    df.loc[denied_mask, "Lifestar vs Customer"] = -claimed_amount
    # Total Approved vs Claimed
    df.loc[denied_mask, "Total Approved vs Claimed"] = -claimed_amount
except Exception as e:
    print("Denied logic failed:", e)          
# For McKesson, missing contract pricing must not fall back to Standard Price.
try:
    if (
        is_mckesson_customer
        and not is_third_party_group
        and "Contract Price" in df.columns
    ):
        product_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False,
            na=False
        )
        no_contract_rows = (
            product_rows
            & pd.to_numeric(df["Contract Price"], errors="coerce").isna()
        )
        current_comments = df["Customer Comments"].astype(str).str.strip()
        eligible_rows = no_contract_rows & ~current_comments.str.contains(
            "Denied",
            case=False,
            na=False
        )
        unit_costs = customer_unit_costs(df)
        use_unit_cost_rows = eligible_rows & unit_costs.notna()
        no_price_rows = eligible_rows & unit_costs.isna()
        df.loc[
            use_unit_cost_rows,
            "Unit Price approved by Lifestar"
        ] = unit_costs.loc[use_unit_cost_rows].map(round_money)
        for column in (
            "Amount approved by Lifestar",
            "Price Variance",
            "Lifestar vs Customer",
            "Total Approved vs Claimed"
        ):
            if column in df.columns:
                df.loc[eligible_rows, column] = pd.NA
        if "Denied" in df.columns:
            df.loc[eligible_rows, "Denied"] = pd.NA
        df.loc[
            use_unit_cost_rows,
            "Customer Comments"
        ] = "Customer Pricing approved as there was no contract pricing found"
        df.loc[
            no_price_rows,
            "Unit Price approved by Lifestar"
        ] = pd.NA
        df.loc[
            no_price_rows,
            "Customer Comments"
        ] = "No contract pricing or customer unit cost found"
except Exception as e:
    print("McKesson no-contract pricing selection failed:", e)
# FINAL CUSTOMER COST OVERRIDE
# Use customer unit cost whenever it is below the selected contract/standard price.
try:
    final_unit_cost = customer_unit_costs(df)
    current_approved_price = pd.to_numeric(
        df["Unit Price approved by Lifestar"],
        errors="coerce"
    )
    final_quantity = pd.to_numeric(df["Quantity"], errors="coerce")
    final_not_denied = ~df["Customer Comments"].astype(str).str.contains(
        "Denied", case=False, na=False
    )
    final_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    final_mask = (
        final_product_rows
        & final_unit_cost.notna()
        & current_approved_price.notna()
        & (final_unit_cost < current_approved_price)
        & pd.to_numeric(df["Contract Price"], errors="coerce").isna()
        & pd.to_numeric(df["Standard Price"], errors="coerce").isna()
        & final_not_denied
        & (not is_third_party_group)
        & (not is_mckesson_customer)
    )
    df.loc[final_mask, "Unit Price approved by Lifestar"] = final_unit_cost[final_mask].map(round_money)
    df.loc[final_mask, "Amount approved by Lifestar"] = pd.Series(
        [
            multiply_money(price, quantity)
            for price, quantity in zip(
                final_unit_cost[final_mask],
                final_quantity[final_mask]
            )
        ],
        index=df.index[final_mask]
    )
    df.loc[final_mask, "Price Variance"] = 0.0
    contract_price = pd.to_numeric(df["Contract Price"], errors="coerce")
    contract_higher_than_cost = (
        final_mask & contract_price.gt(final_unit_cost)
    )
    df.loc[contract_higher_than_cost, "Customer Comments"] = (
        "Customer Pricing approved as Contract Pricing was Higher"
    )
    df.loc[final_mask & ~contract_higher_than_cost, "Customer Comments"] = (
        "Customer Pricing approved as Standard Pricing was Higher"
    )
    if "Lifestar vs Customer" in df.columns:
        df.loc[final_mask, "Lifestar vs Customer"] = 0.0
except Exception as e:
    print("Final customer cost override failed:", e)
# Correct negative-variance rows when the approved unit price exceeds customer cost.
try:
    correction_customer_costs = customer_unit_costs(df)
    correction_approved_prices = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    correction_variances = pd.to_numeric(
        df["Price Variance"], errors="coerce"
    )
    correction_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    correction_not_denied = ~df["Customer Comments"].astype(str).str.contains(
        "Denied",
        case=False,
        na=False
    )
    if "Denied" in df.columns:
        correction_not_denied &= pd.to_numeric(
            df["Denied"], errors="coerce"
        ).fillna(0).eq(0)
    correction_rows = (
        correction_product_rows
        & correction_not_denied
        & correction_customer_costs.notna()
        & correction_approved_prices.gt(correction_customer_costs)
        & pd.to_numeric(df["Contract Price"], errors="coerce").isna()
        & pd.to_numeric(df["Standard Price"], errors="coerce").isna()
        & correction_variances.lt(0)
    )
    df.loc[correction_rows, "Unit Price approved by Lifestar"] = (
        correction_customer_costs.loc[correction_rows].map(round_money)
    )
    df.loc[correction_rows, "Amount approved by Lifestar"] = [
        multiply_money(cost, quantity)
        for cost, quantity in zip(
            correction_customer_costs.loc[correction_rows],
            pd.to_numeric(
                df.loc[correction_rows, "Quantity"], errors="coerce"
            )
        )
    ]
    df.loc[correction_rows, "Price Variance"] = 0.0
    df.loc[correction_rows, "Lifestar vs Customer"] = 0.0
    correction_contract_prices = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    )
    contract_higher_than_cost = (
        correction_rows
        & correction_contract_prices.gt(correction_customer_costs)
    )
    df.loc[
        contract_higher_than_cost, "Customer Comments"
    ] = "Customer Pricing approved as Contract Pricing was Higher"
    df.loc[
        correction_rows & ~contract_higher_than_cost, "Customer Comments"
    ] = "Customer Pricing approved as Standard Pricing was Higher"
except Exception as e:
    print("Negative-variance customer cost correction failed:", e)
# FINAL APPROVED AMOUNT CALCULATION
try:
    def calculate_approved_amount(row):
        try:
            unit_price = Decimal(str(row["Unit Price approved by Lifestar"]))
            quantity = Decimal(str(row["Quantity"]))
            return float(
                (unit_price * quantity).quantize(
                    Decimal("0.01"),
                    rounding=ROUND_HALF_UP
                )
            )
        except (InvalidOperation, TypeError, ValueError):
            return ""

    df["Amount approved by Lifestar"] = df.apply(
        calculate_approved_amount,
        axis=1
    )
except Exception as e:
    print("Final approved amount calculation failed:", e)
# TOTAL ROW BEFORE SUMMARY
try:
    # Columns you want totals for
    total_columns = [
        "EXTENDED COST",
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ]
    # Convert columns safely to numeric
    for col in total_columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0)
    # Create empty total row
    total_row = {col: "" for col in df.columns}
    # Label
    total_row["DESCRIPTION"] = "TOTAL"
    total_row["Total Approved vs Claimed"] = ""
    # Add totals dynamically
    for col in total_columns:
        if col in df.columns:
            total_row[col] = (
                f"{df[col].sum():.4f}"
                if col == "Quantity"
                else (
                    sum_approved_amounts(df[col])
                    if col == "Amount approved by Lifestar"
                    else sum_money(df[col])
                )
            )
    # Find summary start row
    insert_index = len(df)
    if "DESCRIPTION" in df.columns:
        for i, val in enumerate(df["DESCRIPTION"].astype(str)):
            if any(x in val for x in [
                "Sub-Total",
                "Total Due",
                "Piece Processing Fee",
                "Total Rx"
            ]):
                insert_index = i
                break
    # Insert total row BEFORE summary
    df = pd.concat([
        df.iloc[:insert_index],
        pd.DataFrame([total_row]),
        df.iloc[insert_index:]
    ], ignore_index=True)
except Exception as e:
    print("⚠ Total row creation failed:", e)    
# GET SUMMARY DATA
raw_summary_data, _ = extract_inmar_summary(pdf_path)
# Retain footer data for calculations only; the invoice summary is not exported below the table.
summary_data = []
right_summary_rows = []
processing_fee_amount = 0.0
customer_is_mckesson = is_mckesson_customer
processing_fee_rows = [
    row for row in raw_summary_data
    if "processing fee" in str(row.get("DESCRIPTION", "")).casefold()
]
processing_fee_total_rows = [
    row for row in processing_fee_rows
    if "sub-total" in str(row.get("DESCRIPTION", "")).casefold()
    or "total processing fee" in str(row.get("DESCRIPTION", "")).casefold()
]
def processing_fee_row_amount(row):
    return pd.to_numeric(
        str(row.get("EXTENDED COST", ""))
        .replace("$", "")
        .replace(",", "")
        .strip(),
        errors="coerce"
    )

nonzero_total_fee_rows = [
    row for row in processing_fee_total_rows
    if pd.notna(processing_fee_row_amount(row))
    and round_money(processing_fee_row_amount(row)) != 0
]
nonzero_fee_rows = [
    row for row in processing_fee_rows
    if pd.notna(processing_fee_row_amount(row))
    and round_money(processing_fee_row_amount(row)) != 0
]
if nonzero_total_fee_rows:
    fee_row = nonzero_total_fee_rows[-1]
elif nonzero_fee_rows:
    fee_row = nonzero_fee_rows[-1]
elif processing_fee_total_rows:
    fee_row = processing_fee_total_rows[-1]
elif processing_fee_rows:
    fee_row = processing_fee_rows[-1]
else:
    fee_row = None
if fee_row is not None:
    processing_fee_amount = processing_fee_row_amount(fee_row)
    if pd.isna(processing_fee_amount):
        processing_fee_amount = 0.0
# FINAL RIGHT SUMMARY CALCULATION
try:
    # CLEAN APPROVED COLUMN
    approved_series = pd.to_numeric(
        df["Amount approved by Lifestar"]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    ).fillna(0.0)
    # CLEAN STATE COLUMN
    state_series = (
        df["State"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    # KEEP ONLY BLANK STATE ROWS
    non_state_mask = (
        state_series == ""
    )
    # REMOVE TOTAL ROWS
    total_mask = (
        df["DESCRIPTION"]
        .fillna("")
        .astype(str)
        .str.upper()
        .str.strip()
        != "TOTAL"
    )
    # KEEP ONLY PRODUCT ROWS
    ndc_mask = (
        df["NDC/UPC"]
        .fillna("")
        .astype(str)
        .str.strip()
        != ""
    )
    # FINAL FILTER
    final_mask = (
        non_state_mask
        &
        total_mask
        &
        ndc_mask
    )
    # FINAL TOTAL
    approved_total = sum_money(approved_series.loc[final_mask])
    approved_quantity_total = pd.to_numeric(
        df.loc[final_mask, "Quantity"], errors="coerce"
    ).fillna(0).sum()
    print(
        "FINAL Approved Total:",
        approved_total
    )
    # Update the right summary without changing the invoice summary on the left.
    for row in right_summary_rows:
        description = str(
            row.get("DESCRIPTION", "")
        ).strip().casefold()
        if "total rx regular pieces processed" in description:
            row["Quantity"] = approved_quantity_total
        elif (
            description in {"sub-total", "total due"}
            or "sub-total rx piece processed value" in description
            or "sub-total rx regular piece processed value" in description
        ):
            row["Amount approved by Lifestar"] = approved_total
            print(
                "Updated Summary:",
                approved_total
            )
except Exception as e:
    print(
        "Final summary calculation failed:",
        e
    )
# Do not append blank padding or the invoice footer summary below the total.
# APPLY #N/A ONLY TO VALID DATA ROWS
cols_to_fix = [
    "SAP Expiry Date",
    "Date Check",
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "Mckesson Sales Verification",
    "OTB Sales",
]
for index, row in df.iterrows():
    # Skip completely blank rows
    if all(pd.isna(x) or str(x).strip() == "" for x in row.values):
        continue
    # Skip summary rows
    row_text = " ".join([str(x) for x in row.values])
    if any(keyword in row_text for keyword in [
        "Sub-Total",
        "Total",
        "Processing Fee",
        "Piece"
    ]):
        continue
    # Process ONLY real data rows
    for col in cols_to_fix:
        if col in df.columns:
            val = row[col]
            if pd.isna(val) or str(val).strip() == "":
                df.at[index, col] = "#N/A"
                # REMOVE INVALID ROWS
if (
    str(prefix_value).strip().upper() == "KSP"
    and "Contract Price" in df.columns
    and "Customer Comments" in df.columns
):
    ksp_contract_rows = pd.to_numeric(
        df["Contract Price"], errors="coerce"
    ).notna()
    not_denied_rows = ~df["Customer Comments"].astype(str).str.contains(
        "Denied", case=False, na=False
    )
    df.loc[
        ksp_contract_rows & not_denied_rows,
        "Customer Comments"
    ] = "Kaiser Direct Pricing Given"
if "State" in df.columns and not df["State"].fillna("").astype(str).str.strip().ne("").any():
    df.drop(columns=["State"], inplace=True)
df["__Contract Price Available"] = (
    pd.to_numeric(df["Contract Price"], errors="coerce").notna()
    if "Contract Price" in df.columns
    else False
)
df["__Standard Price Available"] = (
    pd.to_numeric(df["Standard Price"], errors="coerce").notna()
    if "Standard Price" in df.columns
    else False
)
df.drop(columns=["__PARTIAL_DIMENSIONS"], errors="ignore", inplace=True)
df.rename(columns={"SIZE/DSG": "Pkg Size"}, inplace=True)
final_columns = [
    "State",
    "NDC/UPC",
    "DESCRIPTION",
    "LOT#",
    "EXP.DATE",
    "Pkg Size",
    "F/P/E",
    "QTY",
    "PARTIAL",
    "UNIT COST",
    "EXTENDED COST",
    "Dosage",
    "Quantity",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Customer Comments",
    "__Contract Price Available",
    "__Standard Price Available",
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Concatenate",
    "SAP NDC",
    "SAP Expiry Date",
    "Date Check",
    
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "Mckesson Sales Verification",
    "Cencora Sales Verification",
    "Cardinal Sales Verification",
    "OTB Sales",
    "Cold Storage",

]
if is_third_party_group:
    df["Approval Received Date"] = datetime.now().strftime("%m/%d/%Y")
    final_columns.insert(
        final_columns.index("Customer Comments") + 1,
        "Approval Received Date"
    )
if (
    is_pharmalink_units_in_pkg_report
    and "NDC PREFIX" in df.columns
):
    final_columns.insert(
        final_columns.index("NDC/UPC") + 1,
        "NDC PREFIX"
    )
# Keep the requested analysis columns in every exported workbook.
required_output_columns = [
    "Dosage",
    "Quantity",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Customer Comments",
    "Lifestar vs Customer",
    "Total Approved vs Claimed",
    "Concatenate",
    "SAP NDC",
    "SAP Expiry Date",
    "Date Check",
    "6 Months Expiry Check (this should be positive)",
    "12 months Expiry Check (this should be negative)",
    "General Sales Verification",
    "OTB Sales",
]
customer_specific_sales_columns = [
    "Mckesson Sales Verification",
    "Cencora Sales Verification",
    "Cardinal Sales Verification"
]
customer_sales_columns = {
    "MCKESSON": "Mckesson Sales Verification",
    "CENCORA": "Cencora Sales Verification",
    "CARDINAL": "Cardinal Sales Verification",
    "GENERAL": "General Sales Verification"
}
sales_check_column = customer_sales_columns.get(
    sales_check_customer,
    "General Sales Verification"
)
if include_customer_sales_verification:
    required_output_columns.append(sales_check_column)
for column in required_output_columns:
    if column not in df.columns:
        df[column] = ""
columns_to_remove = [
    column for column in customer_specific_sales_columns
    if is_third_party_group or column != sales_check_column
]
df.drop(columns=columns_to_remove, inplace=True, errors="ignore")
final_columns = [col for col in final_columns if col in df.columns]
if vendor in {"PACKINGSLIP", "ARK_RETURN"}:
    final_columns = [
        column for column in final_columns
        if column != "F/P/E"
    ]
df = df[final_columns]
customer_sales_lookup_ready = general_sales_lookup_ready
if (
    include_customer_sales_verification
    and sales_check_customer == "GENERAL"
    and not is_third_party_group
):
    customer_label = re.sub(
        r"\s+",
        " ",
        str(customer_name or remit_to).strip()
    ) or "Customer"
    customer_sales_header = f"{customer_label} Sales Verification"
    if customer_sales_header == "General Sales Verification":
        customer_sales_header = "Customer Sales Verification"
    cuso_column = next(
        (
            column for column in sales_df.columns
            if re.sub(r"[^A-Z0-9]", "", str(column).upper()) == "CUSO"
        ),
        None
    )
    customer_sources = (
        (tracker_wholesaler_name,)
        if tracker_wholesaler_name
        else (customer_name, remit_to)
    )
    customer_candidates = [
        re.sub(r"[^A-Z0-9]", "", str(value).upper())
        for value in customer_sources
        if re.sub(r"[^A-Z0-9]", "", str(value).upper())
    ]
    if cuso_column is None or not customer_candidates:
        customer_sales_lookup_ready = False
        df[customer_sales_header] = ""
        print(
            "Customer-specific sales lookup unavailable:",
            "CUSO column missing" if cuso_column is None
            else "customer name missing"
        )
    else:
        customer_sales_df = sales_df.copy()
        cuso_keys = customer_sales_df[cuso_column].map(
            lambda value: re.sub(r"[^A-Z0-9]", "", str(value).upper())
        )
        cuso_match = cuso_keys.map(
            lambda cuso_key: any(
                candidate in cuso_key
                or (len(cuso_key) >= 4 and cuso_key in candidate)
                for candidate in customer_candidates
            )
        )
        customer_sales_df = customer_sales_df.loc[cuso_match].copy()
        customer_sales_df["FINAL_KEY"] = (
            customer_sales_df["key"]
            .astype(str)
            .str.strip()
            .map(lambda value: re.sub(r"[^A-Z0-9]", "", value.upper()))
        )
        customer_sales_df["QTY"] = pd.to_numeric(
            customer_sales_df["QTY"], errors="coerce"
        ).fillna(0)
        customer_grouped = (
            customer_sales_df.groupby("FINAL_KEY", as_index=False)["QTY"]
            .sum()
        )
        customer_sales_map = dict(zip(
            customer_grouped["FINAL_KEY"],
            customer_grouped["QTY"]
        ))
        customer_match_keys = (
            df["Concatenate"]
            .astype(str)
            .map(lambda value: re.sub(r"[^A-Z0-9]", "", value.upper()))
        )
        df[customer_sales_header] = customer_match_keys.map(
            customer_sales_map
        ).fillna(0)
        print(
            "CUSO-filtered customer sales rows for",
            customer_name or remit_to,
            ":",
            len(customer_sales_df)
        )
    sales_check_column = customer_sales_header
    final_columns = [
        column for column in final_columns
        if column != customer_sales_header
    ]
    sales_column_position = final_columns.index(
        "General Sales Verification"
    ) + 1
    final_columns.insert(sales_column_position, customer_sales_header)
    df = df[final_columns]
try:
    # Ensure column exists
    if "Customer Comments" not in df.columns:
        df["Customer Comments"] = ""
    df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
    # STEP 1: Identify item rows by their NDC/UPC identifier.
    is_item_row = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False
    )
    # STEP 2: SUMMARY ROW DETECTION (VERY STRICT)
    summary_keywords = [
        "Sub-Total",
        "Total",
        "Processing Fee",
        "Piece"
    ]
    is_summary_row = df["DESCRIPTION"].astype(str).str.contains(
        "|".join(summary_keywords),
        case=False,
        na=False
    )
    # Keep pricing comments selected during the contract/standard lookup.
    # Clear comments from summary rows only.
    df.loc[
        is_summary_row,
        "Customer Comments"
    ] = ""
except Exception as e:
    print("Final fallback comment failed:", e)
try:
    sales_cols = [
        "General Sales Verification"
    ]
    if (
        include_customer_sales_verification
        and sales_check_column != "General Sales Verification"
    ):
        sales_cols.append(sales_check_column)
    sales_cols = [column for column in sales_cols if column in df.columns]
    if sales_cols:
        # Ensure column exists
        if "Customer Comments" not in df.columns:
            df["Customer Comments"] = ""
        df["Customer Comments"] = df["Customer Comments"].fillna("").astype(str)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
        )
        # Convert ONLY product rows (CRITICAL FIX)
        for col in sales_cols:
            df.loc[valid_rows, col] = pd.to_numeric(
                df.loc[valid_rows, col], errors="coerce"
            ).fillna(0)
        # VALID ROWS ONLY (STRICT FILTER)
        valid_rows = (
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
        )
        if (
            (include_customer_sales_verification or is_third_party_group)
            and customer_sales_lookup_ready
            and sales_check_column in df.columns
        ):
            sales_zero = pd.to_numeric(
                df[sales_check_column],
                errors="coerce"
            ).fillna(0).eq(0)
            # DO NOT TOUCH ALREADY DENIED
            not_denied = ~df["Customer Comments"].str.contains(
                "Denied", case=False, na=False
            )
            # FINAL MASK
            mask = valid_rows & sales_zero & not_denied
            # APPLY ONLY COMMENT (NO EXTRA COLUMN, NO STRUCTURE CHANGE)
            df.loc[mask, "Customer Comments"] = (
                "Denied: Sale could not be verified"
            )
            df.loc[mask, "Unit Price approved by Lifestar"] = 0
        elif (
            include_customer_sales_verification
            and customer_sales_lookup_ready
            and sales_check_column not in df.columns
        ):
            print(
                "Sales verification denial check skipped: "
                f"{sales_check_column!r} is missing"
            )
    elif include_customer_sales_verification:
        print(
            "Sales verification denial check skipped: "
            f"{sales_check_column!r} is missing"
        )
except Exception as e:
    print("⚠ Sales verification fix failed:", e)
# HARD CLEAN: REMOVE ALL SALES VALUES FROM NON-PRODUCT ROWS
try:
    if sales_cols:
        # Identify NON-product rows (subtotal, totals, blank rows)
        non_product_rows = ~(
            df["NDC/UPC"].notna() &
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False
            )
        )
        for col in sales_cols:
            # FORCE CLEAR everything in subtotal rows
            df.loc[non_product_rows, col] = ""
except Exception as e:
    print("⚠ Subtotal cleanup failed:", e)
# FINAL CLEANUP FOR TOTAL ROW
try:
    total_idx_list = df.index[
        df["DESCRIPTION"].astype(str).str.upper() == "TOTAL"
    ].tolist()
    if total_idx_list:
        total_idx = total_idx_list[0]
        # Force ALL unused columns blank
        for col in df.columns:
            # Keep only these columns populated
            allowed_columns = [
                "DESCRIPTION",
                "QTY",
                "UNIT COST",
                "EXTENDED COST",
                "Quantity",
                "Amount approved by Lifestar",
                "Denied",
                "Price Variance"
            ]
            if col not in allowed_columns:
                df.at[total_idx, col] = ""
        # Remove any remaining Excel-like errors
        df = df.replace([
            "#N/A",
            "#VALUE!",
            "#REF!",
            "#DIV/0!",
            "nan",
            "NaN",
            "NaT",
            None
        ], "")
except Exception as e:
    print("Final TOTAL cleanup failed:", e)
# Keep four decimal places for every numeric Quantity cell in the export.
if "Quantity" in df.columns:
    numeric_quantity = pd.to_numeric(df["Quantity"], errors="coerce")
    numeric_quantity_mask = numeric_quantity.notna()
    df.loc[numeric_quantity_mask, "Quantity"] = numeric_quantity[
        numeric_quantity_mask
    ].round(4)
# FINAL AMOUNT RECALCULATION AFTER ALL PRICE OVERRIDES
try:
    final_customer_costs = customer_unit_costs(df)

    def calculate_final_amount(row):
        try:
            return approved_line_amount(
                row["Unit Price approved by Lifestar"],
                row["Quantity"],
                final_customer_costs.loc[row.name]
            )
        except (KeyError, InvalidOperation, TypeError, ValueError):
            return ""

    df["Amount approved by Lifestar"] = df.apply(
        calculate_final_amount,
        axis=1
    )
except Exception as e:
    print("Final amount recalculation failed:", e)
# FINAL LIFESTAR VS CUSTOMER CALCULATION
try:
    final_approved_price = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    final_customer_cost = customer_unit_costs(df)
    df["Lifestar vs Customer"] = (
        final_approved_price - final_customer_cost
    ).map(round_money)
  
except Exception as e:
    print("Final Lifestar vs Customer calculation failed:", e)
# FINAL TOTAL OF APPROVED AMOUNTS
try:
    final_amounts = pd.to_numeric(
        df["Amount approved by Lifestar"], errors="coerce"
    ).fillna(0)

    
    product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False
    )
    approved_total = sum_approved_amounts(final_amounts.loc[product_rows])
    total_rows = df.index[
        df["DESCRIPTION"].astype(str).str.upper().str.strip() == "TOTAL"
    ]
    if len(total_rows):
        df.loc[total_rows[0], "Amount approved by Lifestar"] = approved_total
        df.loc[total_rows[0], "Total Approved vs Claimed"] = ""
    print("FINAL Approved Total:", approved_total)
except Exception as e:
    print("Final approved total failed:", e)
# FINAL EXPORTED AMOUNTS AND VARIANCE
try:
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if claimed_column:
        product_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False
        )
        final_unit_prices = pd.to_numeric(
            df["Unit Price approved by Lifestar"], errors="coerce"
        )
        final_quantities = pd.to_numeric(df["Quantity"], errors="coerce")
        final_customer_costs = customer_unit_costs(df)
        final_approved_amounts = pd.Series(
            [
                approved_line_amount(price, quantity, customer_cost)
                for price, quantity, customer_cost in zip(
                    final_unit_prices,
                    final_quantities,
                    final_customer_costs
                )
            ],
            index=df.index
        )
        df.loc[product_rows, "Amount approved by Lifestar"] = (
            final_approved_amounts[product_rows]
        )
        final_claimed_amounts = pd.to_numeric(
            df[claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        )
        df["Total Approved vs Claimed"] = ""
        df.loc[product_rows, "Total Approved vs Claimed"] = (
            final_approved_amounts[product_rows]
            - final_claimed_amounts[product_rows]
        ).map(round_money)
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            approved_total = sum_approved_amounts(
                final_approved_amounts[product_rows]
            )
            df.loc[total_rows, "Amount approved by Lifestar"] = approved_total
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
        else:
            approved_total = sum_approved_amounts(
                final_approved_amounts[product_rows]
            )
        third_party_low_credit = (
            is_third_party_group
            and product_rows.any()
            and approved_total < float(THIRD_PARTY_MINIMUM_CREDIT)
        )
        tracker_approved_total = approved_total
        summary_rows_mask = df["DESCRIPTION"].astype(str).str.contains(
            r"^(?:TOTAL|SUB-TOTAL|TOTAL APPROVED AMOUNT|PRODUCT TOTAL|PROCESSING FEE|TOTAL DUE)",
            case=False,
            na=False
        )
        if summary_rows_mask.any():
            df.loc[summary_rows_mask, "Total Approved vs Claimed"] = ""
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
        # Keep the total row itself blank even if it was re-created earlier.
        total_rows = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
        if total_rows.any():
            df.loc[total_rows, "Total Approved vs Claimed"] = ""
except Exception as e:
    print("Final export amount/variance calculation failed:", e)
# Reapply denied-sale amounts after all final amount calculations.
try:
    sale_not_verified = df["Customer Comments"].astype(str).str.contains(
        "Denied: Sale could not be verified",
        case=False,
        na=False
    )
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if (
        sale_not_verified.any()
        and claimed_column
    ):
        denied_claimed_amount = pd.to_numeric(
            df.loc[sale_not_verified, claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0).map(round_money)
        df.loc[sale_not_verified, "Unit Price approved by Lifestar"] = 0.0
        df.loc[sale_not_verified, "Amount approved by Lifestar"] = 0.0
        df.loc[sale_not_verified, "Denied"] = denied_claimed_amount
        df.loc[sale_not_verified, "Price Variance"] = 0.0
        df.loc[sale_not_verified, "Lifestar vs Customer"] = -denied_claimed_amount
        df.loc[sale_not_verified, "Total Approved vs Claimed"] = -denied_claimed_amount
except Exception as e:
    print("Final unverified-sales denial calculation failed:", e)
# Reapply third-party OTB no-return denials after all final amount calculations.
try:
    short_dated_no_return = (
        is_third_party_group
        & df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False
        )
        & pd.to_numeric(
            df["OTB Sales"], errors="coerce"
        ).fillna(0).gt(0)
    )
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    if short_dated_no_return.any() and claimed_column:
        df.loc[
            short_dated_no_return,
            "Customer Comments"
        ] = short_dated_no_return_comment
        denied_claimed_amount = pd.to_numeric(
            df.loc[short_dated_no_return, claimed_column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        ).fillna(0.0).map(round_money)
        df.loc[
            short_dated_no_return,
            "Unit Price approved by Lifestar"
        ] = 0.0
        df.loc[
            short_dated_no_return,
            "Amount approved by Lifestar"
        ] = 0.0
        df.loc[short_dated_no_return, "Denied"] = denied_claimed_amount
        df.loc[short_dated_no_return, "Price Variance"] = 0.0
        df.loc[
            short_dated_no_return,
            "Lifestar vs Customer"
        ] = -denied_claimed_amount
        df.loc[
            short_dated_no_return,
            "Total Approved vs Claimed"
        ] = -denied_claimed_amount
except Exception as e:
    print("Final third-party OTB no-return denial calculation failed:", e)
# Reapply the THIRD PARTY minimum-credit policy after all denial and pricing rules.
try:
    if is_third_party_group and third_party_low_credit:
        policy_item_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False
        )
        sale_not_verified = df["Customer Comments"].astype(str).str.contains(
            "Denied: Sale could not be verified",
            case=False,
            na=False
        )
        short_dated_no_return = df["Customer Comments"].eq(
            short_dated_no_return_comment
        )
        policy_comment_rows = (
            policy_item_rows
            & ~sale_not_verified
            & ~short_dated_no_return
        )
        tracker_approved_total = sum_approved_amounts(
            df.loc[
                policy_item_rows,
                "Amount approved by Lifestar"
            ]
        )
        df.loc[policy_comment_rows, "Customer Comments"] = (
            third_party_credit_comment
        )
        claimed_column = (
            "EXTENDED COST"
            if "EXTENDED COST" in df.columns
            else "EXTENDED_PRICE"
            if "EXTENDED_PRICE" in df.columns
            else None
        )
        if claimed_column:
            policy_claimed_amount = pd.to_numeric(
                df.loc[policy_item_rows, claimed_column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0).map(round_money)
            df.loc[
                policy_item_rows, "Amount approved by Lifestar"
            ] = 0.0
            df.loc[policy_item_rows, "Denied"] = policy_claimed_amount
            df.loc[policy_item_rows, "Price Variance"] = 0.0
            df.loc[
                policy_item_rows, "Lifestar vs Customer"
            ] = -policy_claimed_amount
            df.loc[
                policy_item_rows, "Total Approved vs Claimed"
            ] = -policy_claimed_amount
except Exception as e:
    print("Final THIRD PARTY minimum-credit policy failed:", e)
# Normalize every monetary result after all scenario-specific overrides.
money_columns = [
    "UNIT COST",
    "UNIT_PRICE",
    "EXTENDED COST",
    "EXTENDED_PRICE",
    "Contract Price",
    "Standard Price",
    "Unit Price approved by Lifestar",
    "Amount approved by Lifestar",
    "Denied",
    "Price Variance",
    "Lifestar vs Customer",
    "Total Approved vs Claimed"
]
for column in money_columns:
    if column in df.columns:
        numeric_values = pd.to_numeric(
            df[column]
            .astype(str)
            .str.replace(r"[$,]", "", regex=True)
            .str.strip(),
            errors="coerce"
        )
        df[column] = numeric_values.map(round_money)
# Reapply customer unit cost for negative-variance product rows after overrides.
final_claimed_column = (
    "EXTENDED COST"
    if "EXTENDED COST" in df.columns
    else "EXTENDED_PRICE"
    if "EXTENDED_PRICE" in df.columns
    else None
)
if (
    final_claimed_column
    and not is_third_party_group
    and not is_mckesson_customer
):
    final_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    final_customer_costs = customer_unit_costs(df)
    final_denied_amounts = pd.to_numeric(
        df["Denied"].astype(str).str.replace(r"[$,]", "", regex=True).str.strip(),
        errors="coerce"
    ).fillna(0)
    final_denied_comments = df["Customer Comments"].astype(str).str.contains(
        "Denied",
        case=False,
        na=False
    )
    if "__Contract Price Available" in df.columns:
        final_contract_available = (
            df["__Contract Price Available"].fillna(False).astype(bool)
        )
    elif "Contract Price" in df.columns:
        final_contract_available = pd.to_numeric(
            df["Contract Price"], errors="coerce"
        ).notna()
    else:
        final_contract_available = pd.Series(False, index=df.index)
    if "__Standard Price Available" in df.columns:
        final_standard_available = (
            df["__Standard Price Available"].fillna(False).astype(bool)
        )
    elif "Standard Price" in df.columns:
        final_standard_available = pd.to_numeric(
            df["Standard Price"], errors="coerce"
        ).notna()
    else:
        final_standard_available = pd.Series(False, index=df.index)
    for row_index in df.index[final_product_rows]:
        if final_denied_amounts.loc[row_index] != 0 or final_denied_comments.loc[row_index]:
            continue
        if (
            final_contract_available.loc[row_index]
            or final_standard_available.loc[row_index]
        ):
            continue
        current_price = pd.to_numeric(
            str(df.at[row_index, "Unit Price approved by Lifestar"])
            .replace("$", "")
            .replace(",", "")
            .strip(),
            errors="coerce"
        )
        quantity = pd.to_numeric(
            str(df.at[row_index, "Quantity"]).replace(",", "").strip(),
            errors="coerce"
        )
        claimed_amount = pd.to_numeric(
            str(df.at[row_index, final_claimed_column])
            .replace("$", "")
            .replace(",", "")
            .strip(),
            errors="coerce"
        )
        if pd.isna(current_price) or pd.isna(quantity) or pd.isna(claimed_amount):
            continue
        approved_amount = multiply_money(current_price, quantity)
        customer_cost = final_customer_costs.loc[row_index]
        if (
            not pd.isna(pd.to_numeric(approved_amount, errors="coerce"))
            and round_money(claimed_amount - approved_amount) < 0
            and not pd.isna(customer_cost)
            and not is_mckesson_customer
        ):
            adjusted_price = round_money(customer_cost)
            approved_amount = multiply_money(adjusted_price, quantity)
            df.at[row_index, "Unit Price approved by Lifestar"] = adjusted_price
            df.at[row_index, "Amount approved by Lifestar"] = approved_amount
            df.at[row_index, "Price Variance"] = 0.0
# Preserve the claimed extended amount and use it as the approved amount
# when Lifestar's approved unit price matches the customer's unit cost.
if final_claimed_column:
    product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    customer_costs = customer_unit_costs(df)
    approved_prices = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    extended_amounts = pd.to_numeric(
        df[final_claimed_column]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    same_price_rows = (
        product_rows
        & customer_costs.notna()
        & approved_prices.notna()
        & approved_prices.map(round_money).eq(customer_costs.map(round_money))
        & extended_amounts.notna()
    )
    if "Denied" in df.columns:
        denied_amounts = pd.to_numeric(df["Denied"], errors="coerce").fillna(0)
        same_price_rows &= denied_amounts.eq(0)
    same_price_rows &= ~df["Customer Comments"].astype(str).str.contains(
        "Denied",
        case=False,
        na=False
    )
    df.loc[same_price_rows, "Amount approved by Lifestar"] = (
        extended_amounts.loc[same_price_rows]
    )
    df.loc[same_price_rows, "Total Approved vs Claimed"] = 0.0
    df.loc[same_price_rows, "Price Variance"] = 0.0
# Apply customer unit cost when it is below approved pricing, while preserving
# the existing McKesson, third-party, and denied-row pricing rules.
if (
    final_claimed_column
    and not is_third_party_group
    and not is_mckesson_customer
):
    override_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    customer_costs = customer_unit_costs(df)
    approved_prices = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    override_quantities = pd.to_numeric(df["Quantity"], errors="coerce")
    override_claimed_amounts = pd.to_numeric(
        df[final_claimed_column]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    customer_cost_override_rows = (
        override_product_rows
        & customer_costs.notna()
        & approved_prices.notna()
        & approved_prices.gt(customer_costs)
        & ~df["Customer Comments"].astype(str).str.contains(
            "Denied",
            case=False,
            na=False
        )
    )
    if "Denied" in df.columns:
        customer_cost_override_rows &= pd.to_numeric(
            df["Denied"], errors="coerce"
        ).fillna(0).eq(0)

    customer_cost_override_prices = customer_costs.loc[
        customer_cost_override_rows
    ].map(round_money)
    customer_cost_override_amounts = pd.Series(
        [
            multiply_money(cost, quantity)
            for cost, quantity in zip(
                customer_cost_override_prices,
                override_quantities.loc[customer_cost_override_rows]
            )
        ],
        index=df.index[customer_cost_override_rows]
    )
    df.loc[
        customer_cost_override_rows, "Unit Price approved by Lifestar"
    ] = customer_cost_override_prices
    df.loc[
        customer_cost_override_rows, "Amount approved by Lifestar"
    ] = customer_cost_override_amounts
    df.loc[customer_cost_override_rows, "Price Variance"] = 0.0
    df.loc[customer_cost_override_rows, "Lifestar vs Customer"] = 0.0
    df.loc[
        customer_cost_override_rows, "Total Approved vs Claimed"
    ] = (
        customer_cost_override_amounts
        - override_claimed_amounts.loc[customer_cost_override_rows]
    ).map(round_money)

    if "__Contract Price Available" in df.columns:
        contract_higher_rows = (
            customer_cost_override_rows
            & df["__Contract Price Available"].fillna(False).astype(bool)
        )
    elif "Contract Price" in df.columns:
        contract_prices = pd.to_numeric(
            df["Contract Price"], errors="coerce"
        )
        contract_higher_rows = (
            customer_cost_override_rows
            & contract_prices.gt(customer_costs)
        )
    else:
        contract_higher_rows = pd.Series(False, index=df.index)
    df.loc[
        contract_higher_rows, "Customer Comments"
    ] = "Customer Pricing approved as Contract Pricing was Higher"
    df.loc[
        customer_cost_override_rows & ~contract_higher_rows,
        "Customer Comments"
    ] = "Customer Pricing approved as Standard Pricing was Higher"
# For third-party pricing, use customer unit cost on negative-variance rows.
if final_claimed_column and is_third_party_group:
    third_party_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    third_party_customer_costs = customer_unit_costs(df)
    third_party_approved_prices = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    third_party_price_variance = pd.to_numeric(
        df["Price Variance"], errors="coerce"
    )
    third_party_override_rows = (
        third_party_product_rows
        & third_party_customer_costs.notna()
        & third_party_approved_prices.notna()
        & third_party_approved_prices.gt(third_party_customer_costs)
        & third_party_price_variance.lt(0)
        & ~df["Customer Comments"].astype(str).str.contains(
            "Denied",
            case=False,
            na=False
        )
    )
    if "Denied" in df.columns:
        third_party_override_rows &= pd.to_numeric(
            df["Denied"], errors="coerce"
        ).fillna(0).eq(0)
    print(
        "[PRICING DEBUG] Third-party customer-cost overrides:",
        int(third_party_override_rows.sum())
    )

    third_party_override_prices = third_party_customer_costs.loc[
        third_party_override_rows
    ].map(round_money)
    third_party_override_amounts = pd.Series(
        [
            multiply_money(cost, quantity)
            for cost, quantity in zip(
                third_party_override_prices,
                pd.to_numeric(
                    df.loc[third_party_override_rows, "Quantity"],
                    errors="coerce"
                )
            )
        ],
        index=df.index[third_party_override_rows]
    )
    third_party_claimed_amounts = pd.to_numeric(
        df.loc[third_party_override_rows, final_claimed_column]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    df.loc[
        third_party_override_rows, "Unit Price approved by Lifestar"
    ] = third_party_override_prices
    df.loc[
        third_party_override_rows, "Amount approved by Lifestar"
    ] = third_party_override_amounts
    df.loc[third_party_override_rows, "Price Variance"] = 0.0
    df.loc[third_party_override_rows, "Lifestar vs Customer"] = 0.0
    df.loc[
        third_party_override_rows, "Total Approved vs Claimed"
    ] = (
        third_party_override_amounts - third_party_claimed_amounts
    ).map(round_money)
    df.loc[
        third_party_override_rows, "Customer Comments"
    ] = "Customer Pricing approved as Standard Pricing was Higher"
# McKesson contract rows also use customer unit cost when approved pricing is
# higher, without changing McKesson's no-contract pricing behavior.
if is_mckesson_customer and not is_third_party_group and final_claimed_column:
    mckesson_product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    mckesson_customer_costs = customer_unit_costs(df)
    mckesson_approved_prices = pd.to_numeric(
        df["Unit Price approved by Lifestar"], errors="coerce"
    )
    if "__Contract Price Available" in df.columns:
        mckesson_has_contract = (
            df["__Contract Price Available"].fillna(False).astype(bool)
        )
    elif "Contract Price" in df.columns:
        mckesson_has_contract = pd.to_numeric(
            df["Contract Price"], errors="coerce"
        ).notna()
    else:
        mckesson_has_contract = pd.Series(False, index=df.index)
    mckesson_override_rows = (
        mckesson_product_rows
        & mckesson_has_contract
        & mckesson_customer_costs.notna()
        & mckesson_approved_prices.notna()
        & mckesson_approved_prices.gt(mckesson_customer_costs)
        & ~df["Customer Comments"].astype(str).str.contains(
            "Denied",
            case=False,
            na=False
        )
    )
    if "Denied" in df.columns:
        mckesson_override_rows &= pd.to_numeric(
            df["Denied"], errors="coerce"
        ).fillna(0).eq(0)
    mckesson_override_prices = mckesson_customer_costs.loc[
        mckesson_override_rows
    ].map(round_money)
    mckesson_override_amounts = pd.Series(
        [
            multiply_money(cost, quantity)
            for cost, quantity in zip(
                mckesson_override_prices,
                pd.to_numeric(df.loc[mckesson_override_rows, "Quantity"], errors="coerce")
            )
        ],
        index=df.index[mckesson_override_rows]
    )
    mckesson_claimed_amounts = pd.to_numeric(
        df.loc[mckesson_override_rows, final_claimed_column]
        .astype(str)
        .str.replace(r"[$,]", "", regex=True)
        .str.strip(),
        errors="coerce"
    )
    df.loc[
        mckesson_override_rows, "Unit Price approved by Lifestar"
    ] = mckesson_override_prices
    df.loc[
        mckesson_override_rows, "Amount approved by Lifestar"
    ] = mckesson_override_amounts
    df.loc[mckesson_override_rows, "Price Variance"] = 0.0
    df.loc[mckesson_override_rows, "Lifestar vs Customer"] = 0.0
    df.loc[
        mckesson_override_rows, "Total Approved vs Claimed"
    ] = (
        mckesson_override_amounts - mckesson_claimed_amounts
    ).map(round_money)
    df.loc[
        mckesson_override_rows, "Customer Comments"
    ] = "Customer Pricing approved as Contract Pricing was Higher"
# Rebuild the TOTAL row from final product values after all overrides.
try:
    subtotal_mask = df["DESCRIPTION"].astype(str).str.strip().str.upper().eq(
        "SUB-TOTAL"
    )
    df = df.loc[~subtotal_mask].copy()
    total_rows = df.index[
        df["DESCRIPTION"].astype(str).str.strip().str.upper().eq("TOTAL")
    ]
    product_rows = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False
    )
    claimed_column = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    total_columns = [
        claimed_column,
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ]
    rounding_difference = 0.0
    rounding_off_row = None
    if len(total_rows):
        if claimed_column:
            claimed_amounts = pd.to_numeric(
                df[claimed_column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0)
            approved_amounts = pd.to_numeric(
                df["Amount approved by Lifestar"]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0)
            denied_amounts = pd.to_numeric(
                df["Denied"]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0)
            previous_variance_total = sum_money(
                df.loc[product_rows, "Price Variance"]
            )
            recalculated_variance = (
                claimed_amounts - approved_amounts - denied_amounts
            ).map(round_money)
            df.loc[product_rows, "Price Variance"] = (
                recalculated_variance.loc[product_rows]
            )
            recalculated_variance_total = sum_money(
                df.loc[product_rows, "Price Variance"]
            )
            print(
                "[PRICE VARIANCE DEBUG] Recalculated product variance "
                f"from claimed - approved - denied: "
                f"previous_total={previous_variance_total:.2f}, "
                f"recalculated_total={recalculated_variance_total:.2f}"
            )
        for column in (column for column in total_columns if column and column in df.columns):
            values = pd.to_numeric(
                df.loc[product_rows, column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0)
            total_value = values.sum()
            df.loc[total_rows, column] = (
                f"{total_value:.4f}"
                if column == "Quantity"
                else (
                    sum_approved_amounts(values)
                    if column in {"Amount approved by Lifestar", claimed_column}
                    else sum_money(values)
                )
            )
        approved_total = sum_approved_amounts(
            df.loc[product_rows, "Amount approved by Lifestar"]
        )
        hide_third_party_total_label = (
            is_third_party_group
            and approved_total < float(THIRD_PARTY_MINIMUM_CREDIT)
        )
        if claimed_column:
            claimed_total = sum_money(df.loc[product_rows, claimed_column])
            reconciled_total = sum_money([
                sum_money(df.loc[product_rows, "Amount approved by Lifestar"]),
                sum_money(df.loc[product_rows, "Denied"]),
                sum_money(df.loc[product_rows, "Price Variance"])
            ])
            if claimed_total != reconciled_total:
                print(
                    "[ROUNDING DEBUG] Claimed and reconciled totals differ: "
                    f"claimed={claimed_total:.2f}, "
                    f"reconciled={reconciled_total:.2f}; "
                    "calculating export rounding difference."
                )
                rounding_difference = calculate_export_rounding_difference(
                    df,
                    product_rows,
                    claimed_column
                )
            else:
                print(
                    "[ROUNDING DEBUG] No adjustment needed: "
                    f"claimed={claimed_total:.2f}, "
                    f"reconciled={reconciled_total:.2f}; "
                    "rounding_difference=0.00"
                )
            print(
                "[ROUNDING DEBUG] Rounding row decision: "
                f"difference={rounding_difference:.2f}, "
                f"row_added={bool(rounding_difference)}"
            )
            if rounding_difference:
                rounding_off_row = {
                    column: "" for column in df.columns
                }
                rounding_off_row["DESCRIPTION"] = "Rounding off"
                rounding_off_row["Amount approved by Lifestar"] = (
                    rounding_difference
                )
        has_processing_fee = (
            bool(processing_fee_rows)
            and claimed_column is not None
            and round_money(processing_fee_amount) != 0
        )
        if claimed_column and (has_processing_fee or rounding_off_row is not None):
            product_total_index = int(total_rows[0])
            product_total_row = df.loc[product_total_index].copy()
            df.loc[total_rows, "DESCRIPTION"] = "TOTAL"

            product_claimed = pd.to_numeric(
                product_total_row.get(claimed_column, 0), errors="coerce"
            )
            product_approved = pd.to_numeric(
                product_total_row.get("Amount approved by Lifestar", 0),
                errors="coerce"
            )
            product_denied = pd.to_numeric(
                product_total_row.get("Denied", 0), errors="coerce"
            )
            product_claimed = 0 if pd.isna(product_claimed) else product_claimed
            product_approved = 0 if pd.isna(product_approved) else product_approved
            product_denied = 0 if pd.isna(product_denied) else product_denied

            processing_fee_row = {column: "" for column in df.columns}
            processing_fee_row["DESCRIPTION"] = "Processing Fee"
            processing_fee_row[claimed_column] = round_money(processing_fee_amount)
            if customer_is_mckesson:
                processing_fee_row["Amount approved by Lifestar"] = round_money(
                    processing_fee_amount
                )
            else:
                processing_fee_row["Denied"] = round_money(processing_fee_amount)

            subtotal_row = {column: "" for column in df.columns}
            subtotal_row["DESCRIPTION"] = (
                ""
                if hide_third_party_total_label
                else "Total Approved Amount"
            )
            subtotal_row["QTY"] = product_total_row.get("QTY", "")
            subtotal_row["Quantity"] = product_total_row.get("Quantity", "")
            subtotal_row[claimed_column] = sum_money([
                product_claimed,
                processing_fee_amount
            ])
            subtotal_row["Amount approved by Lifestar"] = sum_approved_amounts([
                product_approved,
                rounding_difference,
                processing_fee_amount if customer_is_mckesson else 0
            ])
            subtotal_row["Denied"] = sum_money([
                product_denied,
                0 if customer_is_mckesson else processing_fee_amount
            ])
            subtotal_row["Price Variance"] = product_total_row.get(
                "Price Variance", ""
            )
            if "Total Approved vs Claimed" in subtotal_row:
                subtotal_row["Total Approved vs Claimed"] = ""

            insert_at = product_total_index + 1
            rows_to_insert = []
            if rounding_off_row is not None:
                rows_to_insert.append(rounding_off_row)
            if has_processing_fee:
                rows_to_insert.append(processing_fee_row)
            rows_to_insert.append(subtotal_row)
            df = pd.concat([
                df.iloc[:insert_at],
                pd.DataFrame(rows_to_insert),
                df.iloc[insert_at:]
            ], ignore_index=True)
            if "Total Approved vs Claimed" in df.columns:
                fee_rows = df["DESCRIPTION"].astype(str).str.strip().str.casefold().eq(
                    "processing fee"
                )
                df.loc[fee_rows, "Total Approved vs Claimed"] = ""
        else:
            if not hide_third_party_total_label:
                df.loc[total_rows, "DESCRIPTION"] = "Total Approved Amount"
except Exception as e:
    print("Final total row recalculation failed:", e)
# Ensure expiry denial comments remain after later policy overrides.
try:
    six_month_column = "6 Months Expiry Check (this should be positive)"
    if six_month_column in df.columns:
        six_month_values = pd.to_numeric(
            df[six_month_column],
            errors="coerce"
        )
        expiry_denied_rows = (
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False,
                na=False
            )
            & six_month_values.lt(0)
        )
        if expiry_denied_rows.any():
            claimed_column = (
                "EXTENDED COST"
                if "EXTENDED COST" in df.columns
                else "EXTENDED_PRICE"
                if "EXTENDED_PRICE" in df.columns
                else None
            )
            if claimed_column is None:
                raise ValueError(
                    "Cannot deny negative six-month expiry rows: "
                    "claimed amount column is missing"
                )
            claimed_amounts = pd.to_numeric(
                df.loc[expiry_denied_rows, claimed_column]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            ).fillna(0.0).map(round_money)
            expiry_comment = (
                "Denied : Outside of Return Policy - more than "
                "6 months to expiry date"
            )
            df.loc[
                expiry_denied_rows,
                "Customer Comments"
            ] = expiry_comment
            df.loc[
                expiry_denied_rows,
                "Unit Price approved by Lifestar"
            ] = 0.0
            df.loc[
                expiry_denied_rows,
                "Amount approved by Lifestar"
            ] = 0.0
            df.loc[expiry_denied_rows, "Denied"] = claimed_amounts
            df.loc[expiry_denied_rows, "Price Variance"] = 0.0
            df.loc[
                expiry_denied_rows,
                "Lifestar vs Customer"
            ] = -claimed_amounts
            df.loc[
                expiry_denied_rows,
                "Total Approved vs Claimed"
            ] = -claimed_amounts
            print(
                "Final negative six-month expiry rows denied:",
                int(expiry_denied_rows.sum())
            )
    twelve_month_column = "12 months Expiry Check (this should be negative)"
    if is_third_party_group and twelve_month_column in df.columns:
        twelve_month_values = pd.to_numeric(
            df[twelve_month_column],
            errors="coerce"
        )
        twelve_month_denied_rows = (
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False,
                na=False
            )
            & twelve_month_values.gt(0)
        )
        df.loc[
            twelve_month_denied_rows,
            "Customer Comments"
        ] = "DeniedOutside of Return Policy - more than 12 month expired"
        print(
            "Final positive 12-month expiry comments applied:",
            int(twelve_month_denied_rows.sum())
        )
except Exception as e:
    print("Final expiry denial failed:", e)
# Save dataframe starting from row 2 (leave row 1 for header)
try:
    contract_owner_comment = get_contract_pricing_comment(
        pricing_value,
        group_value
    )
    current_comments = df["Customer Comments"].fillna("").astype(str)
    contract_comment_mask = (
        df["__Contract Price Available"].fillna(False).astype(bool)
        & ~current_comments.str.contains("Denied", case=False, na=False)
        & ~current_comments.str.contains(
            "Customer pricing",
            case=False,
            na=False
        )
    )
    df.loc[contract_comment_mask, "Customer Comments"] = contract_owner_comment
    if not prefix_in_list:
        product_rows = df["NDC/UPC"].astype(str).str.match(
            NDC_PRODUCT_PATTERN,
            case=False,
            na=False
        )
        not_denied_rows = ~df["Customer Comments"].astype(str).str.contains(
            "Denied",
            case=False,
            na=False
        )
        not_customer_pricing_override = ~df["Customer Comments"].astype(str).str.contains(
            r"Customer Pricing approved as (?:Contract|Standard) Pricing was Higher",
            case=False,
            na=False
        )
        df.loc[
            product_rows & not_denied_rows & not_customer_pricing_override,
            "Customer Comments"
        ] = "Standard pricing given"
    df.drop(
        columns=[
            "__Contract Price Available",
            "__Standard Price Available"
        ],
        inplace=True
    )
    product_ndc_mask = df["NDC/UPC"].astype(str).str.match(
        NDC_PRODUCT_PATTERN,
        case=False,
        na=False
    )
    df.loc[product_ndc_mask, "NDC/UPC"] = (
        df.loc[product_ndc_mask, "NDC/UPC"]
        .astype(str)
        .str.replace(r"\D", "", regex=True)
    )
    df.drop(columns=["NDC PREFIX"], inplace=True, errors="ignore")
    final_sap_expiry_values = (
        df["SAP Expiry Date"].astype(str).str.strip().str.upper()
    )
    final_missing_sap_expiry = (
        df["SAP Expiry Date"].isna()
        | final_sap_expiry_values.isin(
            ["", "NAN", "NAT", "NONE", "#N/A", "N/A"]
        )
    )
    final_missing_sales_expiry_rows = (
        df["SAP NDC"].map(normalize_ndc).ne("")
        & ~df["LOT#"].astype(str).str.strip().str.upper().isin(
            ["", "NAN", "UNKNOWN"]
        )
        & final_missing_sap_expiry
    )
    df.loc[
        final_missing_sales_expiry_rows,
        "Customer Comments"
    ] = "Denied:Invalid Lot"
    if is_third_party_group and "PARTIAL" in df.columns:
        partial_text = df["PARTIAL"].fillna("").astype(str).str.strip()
        partial_number = pd.to_numeric(
            partial_text.str.extract(
                r"([-+]?(?:\d+(?:\.\d*)?|\.\d+))",
                expand=False
            ),
            errors="coerce"
        )
        partial_has_value = (
            partial_text.ne("")
            & ~partial_text.str.casefold().isin(
                {"nan", "none", "nat", "<na>"}
            )
            & partial_number.ne(0)
        )
        partial_item_rows = (
            df["NDC/UPC"].astype(str).str.match(
                NDC_PRODUCT_PATTERN,
                case=False,
                na=False
            )
            & partial_has_value
        )
        if partial_item_rows.any():
            df.loc[
                partial_item_rows,
                "Customer Comments"
            ] = "Denied:Partial"
            df.loc[
                partial_item_rows,
                "Unit Price approved by Lifestar"
            ] = 0.0
            df.loc[
                partial_item_rows,
                "Amount approved by Lifestar"
            ] = 0.0
            df.loc[
                partial_item_rows,
                "Price Variance"
            ] = 0.0
            partial_claimed_column = (
                "EXTENDED COST"
                if "EXTENDED COST" in df.columns
                else "EXTENDED_PRICE"
                if "EXTENDED_PRICE" in df.columns
                else None
            )
            if partial_claimed_column:
                partial_claimed_amount = pd.to_numeric(
                    df.loc[partial_item_rows, partial_claimed_column]
                    .astype(str)
                    .str.replace(r"[$,]", "", regex=True)
                    .str.strip(),
                    errors="coerce"
                ).fillna(0.0)
            else:
                partial_claimed_amount = pd.Series(
                    0.0,
                    index=df.index[partial_item_rows]
                )
            df.loc[
                partial_item_rows,
                "Denied"
            ] = partial_claimed_amount
            df.loc[
                partial_item_rows,
                "Lifestar vs Customer"
            ] = -partial_claimed_amount
            df.loc[
                partial_item_rows,
                "Total Approved vs Claimed"
            ] = -partial_claimed_amount
            print(
                "Final rows marked Denied:Partial:",
                int(partial_item_rows.sum())
            )
    print(
        "Final rows marked Denied:Invalid Lot for missing SAP expiry:",
        int(final_missing_sales_expiry_rows.sum())
    )
    print(
        "Contract pricing comment source:",
        repr(pricing_value),
        "→",
        contract_owner_comment
    )
    tracker_product_digits = (
        df["NDC/UPC"]
        .fillna("")
        .astype(str)
        .str.replace(r"\D", "", regex=True)
        .str.len()
    )
    tracker_product_rows = tracker_product_digits.isin({10, 11, 12, 13})

    def terminal_numeric_value(value):
        if value is None or pd.isna(value):
            return float("nan")
        return pd.to_numeric(
            str(value)
            .replace("$", "")
            .replace(",", "")
            .strip(),
            errors="coerce"
        )

    customer_costs_for_terminal = customer_unit_costs(df)
    claimed_column_for_terminal = (
        "EXTENDED COST"
        if "EXTENDED COST" in df.columns
        else "EXTENDED_PRICE"
        if "EXTENDED_PRICE" in df.columns
        else None
    )
    terminal_amounts_by_index = {}
    for row_index in df.index[tracker_product_rows]:
        row = df.loc[row_index]
        quantity = terminal_numeric_value(row.get("Quantity", ""))
        qty = terminal_numeric_value(row.get("QTY", ""))
        fpe_value = row.get("F/P/E", "")
        fpe = (
            ""
            if fpe_value is None or pd.isna(fpe_value)
            else str(fpe_value).strip().upper()
        )
        partial_value = row.get("PARTIAL", "")
        partial_text = (
            ""
            if partial_value is None or pd.isna(partial_value)
            else str(partial_value).strip()
        )
        partial = terminal_numeric_value(partial_value)
        if "%" in partial_text:
            partial = terminal_numeric_value(
                partial_text.replace("%", "")
            ) / 100
        dosage = terminal_numeric_value(row.get("Dosage", ""))
        package_size_value = row.get("SIZE/DSG", "")
        package_size = terminal_numeric_value(package_size_value)
        package_size_text = (
            ""
            if package_size_value is None or pd.isna(package_size_value)
            else str(package_size_value).strip()
        )
        dimensions_based_partial = (
            bool(partial_text)
            and pd.notna(partial)
            and partial > 0
            and bool(package_size_text)
            and pd.isna(package_size)
        )

        if (
            fpe == "E"
            and "Dosage" in df.columns
            and pd.notna(qty)
            and pd.notna(dosage)
            and dosage != 0
        ):
            quantity = qty / dosage
        elif fpe == "P" and "PARTIAL" in df.columns:
            if pd.notna(qty) and (not partial_text or pd.notna(partial)):
                quantity = qty * (partial if partial_text else 0)
        elif not partial_text or (pd.notna(partial) and partial == 0):
            if pd.notna(qty):
                quantity = qty
        elif not dimensions_based_partial and fpe in {"", "F"}:
            if (
                not fpe
                and pd.notna(partial)
                and pd.notna(package_size)
                and package_size > 0
            ):
                quantity = partial / package_size
            elif pd.notna(qty):
                quantity = qty

        if pd.notna(quantity):
            quantity = float(
                Decimal(str(quantity)).quantize(
                    Decimal("0.0001"),
                    rounding=ROUND_HALF_UP
                )
            )

        approved_unit_price = terminal_numeric_value(
            row.get("Unit Price approved by Lifestar", "")
        )
        customer_unit_cost = terminal_numeric_value(
            customer_costs_for_terminal.loc[row_index]
        )
        denied_amount = terminal_numeric_value(row.get("Denied", ""))
        customer_comment = str(row.get("Customer Comments", "")).casefold()
        matches_customer_price = (
            claimed_column_for_terminal is not None
            and pd.notna(approved_unit_price)
            and pd.notna(customer_unit_cost)
            and round_money(approved_unit_price)
            == round_money(customer_unit_cost)
            and (pd.isna(denied_amount) or denied_amount == 0)
            and "denied" not in customer_comment
        )
        if matches_customer_price:
            terminal_amounts_by_index[row_index] = row.get(
                claimed_column_for_terminal,
                ""
            )
        elif pd.notna(approved_unit_price) and pd.notna(quantity):
            terminal_amounts_by_index[row_index] = multiply_money(
                approved_unit_price,
                quantity
            )
        else:
            terminal_amounts_by_index[row_index] = ""

    terminal_approved_total = sum_approved_amounts(
        terminal_amounts_by_index.values()
    )
    rounding_rows_for_terminal = df["DESCRIPTION"].astype(str).str.strip().str.casefold().eq(
        "rounding off"
    )
    terminal_rounding_total = sum_approved_amounts(
        df.loc[
            rounding_rows_for_terminal,
            "Amount approved by Lifestar"
        ]
    )
    terminal_total_with_processing_fee = sum_approved_amounts([
        terminal_approved_total,
        processing_fee_amount if customer_is_mckesson else 0
    ])
    # print("FINAL Amount approved by Lifestar values:")
    for excel_row, (row_index, row) in enumerate(df.iterrows(), start=3):
        description_value = row.get("DESCRIPTION", "")
        description = (
            ""
            if pd.isna(description_value)
            else str(description_value).strip()
        )
        normalized_description = description.casefold()
        if row_index in terminal_amounts_by_index:
            amount_value = terminal_amounts_by_index[row_index]
        elif normalized_description == "total":
            amount_value = terminal_approved_total
        elif (
            normalized_description == "processing fee"
            and customer_is_mckesson
        ):
            amount_value = processing_fee_amount
        elif normalized_description in {
            "total approved amount",
            "sub-total"
        }:
            preceding_descriptions = {
                str(value).strip().casefold()
                for value in df.iloc[:excel_row - 3]["DESCRIPTION"]
            }
            if {"total", "processing fee"}.issubset(
                preceding_descriptions
            ):
                amount_value = sum_approved_amounts([
                    terminal_approved_total,
                    terminal_rounding_total,
                    processing_fee_amount if customer_is_mckesson else 0
                ])
            else:
                amount_value = terminal_approved_total
        else:
            amount_value = row.get("Amount approved by Lifestar", "")
        if pd.isna(amount_value) or str(amount_value).strip() == "":
            continue
        numeric_amount = terminal_numeric_value(amount_value)
        amount_display = (
            f"${numeric_amount:,.2f}"
            if pd.notna(numeric_amount)
            else str(amount_value)
        )
        ndc_value = row.get("NDC/UPC", "")
        ndc = (
            ""
            if pd.isna(ndc_value)
            else str(ndc_value).strip()
        )
        print(
            f"  Excel row {excel_row}: "
            f"{description or 'No description'} | "
            f"NDC/UPC {ndc or 'N/A'} | {amount_display}"
        )
    print(
        "FINAL Approved Amount by Lifestar + Processing Fee: "
        f"${terminal_total_with_processing_fee:,.2f}"
    )
    tracker_approved_total = terminal_total_with_processing_fee
    df.to_excel(excel_path, index=False, startrow=1)
except PermissionError:
    fallback_excel_path = os.path.join(
        EXCEL_DIR,
        f"{pdf_name}- Processed File_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )
    print(f"Output file is locked: {excel_path}")
    print(f"Saving to: {fallback_excel_path}")
    excel_path = fallback_excel_path
    df.to_excel(excel_path, index=False, startrow=1)
wb = load_workbook(excel_path)
ws = wb.active
# HEADER VALUES (ROW 1)
ws["A1"] = pdf_display_name
ws["B1"] = customer_name
ws["C1"] = invoice_date
set_excel_date(ws["C1"], invoice_date)
# Place return-window thresholds directly above their matching check columns.
expiry_check_headers = {
    str(cell.value).strip(): cell.column
    for cell in ws[2]
}
six_month_header = "6 Months Expiry Check (this should be positive)"
twelve_month_header = "12 months Expiry Check (this should be negative)"
six_month_column = expiry_check_headers.get(six_month_header)
twelve_month_column = expiry_check_headers.get(twelve_month_header)
plus_180_cell = (
    ws.cell(row=1, column=six_month_column).coordinate
    if six_month_column is not None
    else None
)
minus_365_cell = (
    ws.cell(row=1, column=twelve_month_column).coordinate
    if twelve_month_column is not None
    else None
)
if plus_180_cell:
    ws[plus_180_cell] = "=C1+180"
    ws[plus_180_cell].number_format = "mm/dd/yyyy"
if minus_365_cell:
    ws[minus_365_cell] = "=C1-365"
    ws[minus_365_cell].number_format = "mm/dd/yyyy"
# Keep populated expiry-date fields as Excel dates users can inspect/edit.
for header_cell in ws[2]:
    if str(header_cell.value).strip().upper() not in {
        "EXP.DATE",
        "SAP EXPIRY DATE",
        "APPROVAL RECEIVED DATE"
    }:
        continue
    for row_index in range(3, ws.max_row + 1):
        cell = ws.cell(row=row_index, column=header_cell.column)
        if cell.value is not None and str(cell.value).strip():
            set_excel_date(cell, cell.value)

# Keep Excel calculation enabled when opening the workbook.
wb.calculation.calcMode = "auto"
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
ws.sheet_view.showFormulas = False
# HEADER STYLE (NOW ROW 2 because row 1 is metadata)
header_fill = PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid")
white_header_fill = PatternFill(
    start_color="FFFFFF",
    end_color="FFFFFF",
    fill_type="solid"
)
header_font = Font(bold=True, color="000000")
plain_header_font = Font(bold=True, color="000000")
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
    )
# Apply style to ACTUAL table header (row 2 now)
extended_cost_column = next(
    (cell.column for cell in ws[2]
     if str(cell.value).strip().upper() == "EXTENDED COST"),
    None
)
for cell in ws[2]:
    if extended_cost_column is not None and cell.column <= extended_cost_column:
        cell.fill = white_header_fill
        cell.font = plain_header_font
    else:
        cell.fill = header_fill
        cell.font = header_font
    cell.alignment = header_align
    cell.border = thin_border
    if cell.value:
        ws.column_dimensions[cell.column_letter].width = min(max(len(str(cell.value)) + 2, 12), 20)
    ws.row_dimensions[2].height = 60
sap_ndc_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip().upper() == "SAP NDC"
    ),
    None
)
if sap_ndc_column is not None:
    pink_fill = PatternFill(
        start_color="F4CCCC",
        end_color="F4CCCC",
        fill_type="solid"
    )
    for row in ws.iter_rows(
        min_row=1,
        max_row=2,
        min_col=sap_ndc_column,
        max_col=ws.max_column
    ):
        for cell in row:
            cell.fill = pink_fill
data_align = Alignment(horizontal="left", vertical="center")
data_align = Alignment(horizontal="left", vertical="center", wrap_text=False)
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
    if row[0].row == 2:
        continue
    for cell in row:
        cell.alignment = data_align
for row_index in range(1, ws.max_row + 1):
    if row_index != 2:
        ws.row_dimensions[row_index].height = None
unit_price_column = next(
    (cell.column for cell in ws[2]
     if str(cell.value).strip() == "Unit Price approved by Lifestar"),
    None
)
if unit_price_column is not None:
    unit_price_letter = ws.cell(row=2, column=unit_price_column).column_letter
    ws.column_dimensions[unit_price_letter].width = 20
    for row in ws.iter_rows(
        min_row=2,
        max_row=ws.max_row,
        min_col=unit_price_column,
        max_col=unit_price_column
    ):
        cell = row[0]
        cell.alignment = Alignment(
            horizontal="center" if cell.row == 2 else "left",
            vertical="center",
            wrap_text=True
        )
currency_headers = {
    "UNIT COST",
    "UNIT_PRICE",
    "EXTENDED COST",
    "EXTENDED_PRICE",
    "CONTRACT PRICE",
    "STANDARD PRICE",
    "AMOUNT APPROVED BY LIVESTAR",
    "UNIT PRICE APPROVED BY LIVESTAR",
    "DENIED",
    "PRICE VARIANCE",
    "LIFESTAR VS CUSTOMER",
    "TOTAL APPROVED VS CLAIMED"
}
for header_cell in ws[2]:
    if str(header_cell.value).strip().upper() not in currency_headers:
        continue
    for row in ws.iter_rows(
        min_row=3,
        max_row=ws.max_row,
        min_col=header_cell.column,
        max_col=header_cell.column
    ):
        cell = row[0]
        if isinstance(cell.value, str):
            cleaned_value = cell.value.strip().replace("$", "").replace(",", "")
            numeric_value = pd.to_numeric(cleaned_value, errors="coerce")
            if not pd.isna(numeric_value):
                cell.value = float(numeric_value)
        if isinstance(cell.value, (int, float)):
            cell.number_format = '$#,##0.00;-$#,##0.00'
# Force the two approved pricing columns to display trailing zeroes.
for header_cell in ws[2]:
    if str(header_cell.value).strip() not in {
        "Unit Price approved by Lifestar",
        "Amount approved by Lifestar",
        "EXTENDED COST",
        "EXTENDED_PRICE",
        "Lifestar vs Customer",
        "Total Approved vs Claimed"
    }:
        continue
    for row in ws.iter_rows(
        min_row=3,
        max_row=ws.max_row,
        min_col=header_cell.column,
        max_col=header_cell.column
    ):
        cell = row[0]
        numeric_value = pd.to_numeric(cell.value, errors="coerce")
        if not pd.isna(numeric_value):
            if str(header_cell.value).strip() in {
                "Amount approved by Lifestar",
                "EXTENDED COST",
                "EXTENDED_PRICE"
            }:
                cell.value = float(numeric_value)
                cell.number_format = '$#,##0.00########;-$#,##0.00########'
            else:
                cell.value = round_money(numeric_value)
                cell.number_format = '$#,##0.00;-$#,##0.00'
# Display the approved regular-Rx quantity as a count, not currency.
quantity_summary_column = next(
    (
        cell.column for cell in ws[2]
        if str(cell.value).strip().casefold() == "quantity"
    ),
    None
)
denied_summary_column = next(
    (
        cell.column for cell in ws[2]
        if str(cell.value).strip().casefold() == "denied"
    ),
    None
)
if quantity_summary_column is not None and denied_summary_column is not None:
    for row_index in range(3, ws.max_row + 1):
        quantity_label = str(
            ws.cell(row=row_index, column=quantity_summary_column).value
        ).strip().casefold()
        if "total rx regular pieces processed" in quantity_label:
            ws.cell(
                row=row_index,
                column=denied_summary_column
            ).number_format = "0.####"
for row in ws.iter_rows():
    for cell in row:
        cell_font = copy(cell.font)
        cell_font.name = "Calibri"
        cell_font.sz = 9
        cell.font = cell_font
description_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip().upper() == "DESCRIPTION"
    ),
    None
)
if description_column is not None:
    total_approved_col = next(
        (
            cell.column
            for cell in ws[2]
            if str(cell.value).strip().upper() == "TOTAL APPROVED VS CLAIMED"
        ),
        None
    )
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().upper() not in {
            "PRODUCT TOTAL",
            "TOTAL",
            "SUB-TOTAL",
            "TOTAL APPROVED AMOUNT"
        }:
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            if total_approved_col is not None and cell.column == total_approved_col:
                cell.value = ""
                cell.border = Border()
                continue
            cell_font = copy(cell.font)
            cell_font.name = "Calibri"
            cell_font.sz = 11
            cell_font.bold = True
            cell.font = cell_font
            if cell.column == description_column:
                continue
            cell_border = copy(cell.border)
            cell_border.top = Side(style="thin", color="000000")
            cell_border.bottom = Side(style="double", color="000000")
            cell.border = cell_border
if description_column is not None:
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().casefold() != "processing fee":
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            cell_font = copy(cell.font)
            cell_font.bold = True
            cell_font.color = "000000"
            cell_font.sz = 11
            cell.font = cell_font
            cell_border = copy(cell.border)
            cell_border.bottom = Side()
            cell.border = cell_border
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        if str(row[description_column - 1].value).strip().casefold() != "rounding off":
            continue
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue
            cell_font = copy(cell.font)
            cell_font.name = "Calibri"
            cell_font.sz = 11
            cell_font.bold = True
            cell.font = cell_font
a1_font = copy(ws["A1"].font)
for cell in ws[1]:
    cell_font = copy(cell.font)
    cell_font.bold = True
    cell.font = cell_font
    cell_alignment = copy(cell.alignment)
    cell_alignment.horizontal = "center"
    cell_alignment.vertical = "center"
    cell.alignment = cell_alignment
for column_cells in ws.columns:
    column_letter = column_cells[0].column_letter
    max_content_length = max(
        (
            len(str(cell.value).replace("\n", " "))
            for cell in column_cells
            if cell.value is not None
        ),
        default=0
    )
    ws.column_dimensions[column_letter].width = min(
        max(max_content_length + 2, 12),
        255
    )
for cell in ws[2]:
    cell_alignment = copy(cell.alignment)
    cell_alignment.wrap_text = True
    cell_alignment.horizontal = "center"
    cell_alignment.vertical = "center"
    cell.alignment = cell_alignment
    if str(cell.value).strip() in {
        "Unit Price approved by Lifestar",
        "6 Months Expiry Check (this should be positive)",
        "12 months Expiry Check (this should be negative)"
    }:
        ws.column_dimensions[cell.column_letter].width = 20
comments_column = next(
    (
        cell.column
        for cell in ws[2]
        if str(cell.value).strip() == "Customer Comments"
    ),
    None
)
for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
    if not any(
        "denied" in str(cell.value).casefold()
        for cell in row
        if cell.value is not None
    ):
        continue
    for cell in row:
        if cell.value is None or str(cell.value).strip() == "":
            continue
        cell_font = copy(cell.font)
        cell_font.color = "FFFF0000"
        cell.font = cell_font
# Preserve the calculated fields as live Excel formulas on item and total rows.
header_columns = {
    str(cell.value).strip(): cell.column
    for cell in ws[2]
    if cell.value is not None
}
column_letters = {
    header: ws.cell(row=2, column=column).column_letter
    for header, column in header_columns.items()
}
description_column = header_columns.get("DESCRIPTION")
ndc_column = header_columns.get("NDC/UPC")
product_excel_rows = []
total_excel_rows = []
subtotal_excel_rows = []
for row_index in range(3, ws.max_row + 1):
    description = (
        str(ws.cell(row=row_index, column=description_column).value or "")
        .strip()
        .upper()
        if description_column is not None
        else ""
    )
    if description in {"TOTAL", "TOTAL APPROVED AMOUNT"}:
        total_excel_rows.append(row_index)
    elif description == "SUB-TOTAL":
        subtotal_excel_rows.append(row_index)
    if ndc_column is None:
        continue
    ndc_value = ws.cell(row=row_index, column=ndc_column).value
    ndc_digits = re.sub(r"\D", "", str(ndc_value or ""))
    if len(ndc_digits) in {10, 11, 12, 13}:
        product_excel_rows.append(row_index)

def excel_cell(header, row_index):
    column_letter = column_letters.get(header)
    return f"{column_letter}{row_index}" if column_letter else None

for row_index in product_excel_rows:
    quantity_cell = excel_cell("Quantity", row_index)
    qty_cell = excel_cell("QTY", row_index)
    fpe_cell = excel_cell("F/P/E", row_index)
    dosage_cell = excel_cell("Dosage", row_index)
    partial_cell = excel_cell("PARTIAL", row_index)
    package_size_cell = excel_cell("Pkg Size", row_index)
    if quantity_cell and qty_cell:
        fpe_value = (
            str(ws[fpe_cell].value or "").strip().upper()
            if fpe_cell
            else ""
        )
        partial_value = (
            str(ws[partial_cell].value or "").strip()
            if partial_cell
            else ""
        )
        numeric_partial_value = pd.to_numeric(
            partial_value.replace(",", ""),
            errors="coerce"
        )
        package_size_value = (
            str(ws[package_size_cell].value or "").strip()
            if package_size_cell
            else ""
        )
        numeric_package_size = pd.to_numeric(
            package_size_value.replace(",", ""),
            errors="coerce"
        )
        dimensions_based_partial = (
            bool(partial_value)
            and not pd.isna(numeric_partial_value)
            and numeric_partial_value > 0
            and bool(package_size_value)
            and pd.isna(numeric_package_size)
        )
        quantity_formula = None
        if fpe_value == "E" and dosage_cell:
            quantity_formula = (
                f'=ROUND({qty_cell}/{dosage_cell},4)'
            )
        elif fpe_value == "P" and partial_cell:
            quantity_formula = (
                f'=ROUND({partial_cell}*{qty_cell},4)'
            )
        elif not partial_value or (
            not pd.isna(numeric_partial_value)
            and numeric_partial_value == 0
        ):
            quantity_formula = f'=ROUND({qty_cell},4)'
        elif dimensions_based_partial:
            pass
        elif fpe_value in {"", "F"}:
            if partial_value and pd.isna(numeric_partial_value):
                pass
            elif not fpe_value and partial_value:
                if (
                    not pd.isna(numeric_partial_value)
                    and partial_cell
                    and package_size_cell
                    and not pd.isna(numeric_package_size)
                    and numeric_package_size > 0
                ):
                    quantity_formula = (
                        f'=ROUND({partial_cell}/{package_size_cell},4)'
                    )
            else:
                quantity_formula = f'=ROUND({qty_cell},4)'
        if quantity_formula is not None:
         ws[quantity_cell] = quantity_formula
        ws[quantity_cell].number_format = "0.0000"

    unit_price_cell = excel_cell("Unit Price approved by Lifestar", row_index)
    approved_amount_cell = excel_cell("Amount approved by Lifestar", row_index)
    denied_cell = excel_cell("Denied", row_index)
    variance_cell = excel_cell("Price Variance", row_index)
    claimed_header = (
        "EXTENDED COST"
        if "EXTENDED COST" in header_columns
        else "EXTENDED_PRICE"
    )
    claimed_cell = excel_cell(claimed_header, row_index)
    comment_cell = excel_cell("Customer Comments", row_index)
    policy_denial_test = (
        f'{comment_cell}="{third_party_credit_comment}"'
        if comment_cell
        else "FALSE"
    )
    unit_cost_cells = [
        excel_cell(header, row_index)
        for header in ("UNIT COST", "UNIT_PRICE")
        if header in header_columns
    ]
    if len(unit_cost_cells) > 1:
        unit_cost_cell = (
            f'IF({unit_cost_cells[0]}<>"",'
            f'{unit_cost_cells[0]},{unit_cost_cells[1]})'
        )
    elif unit_cost_cells:
        unit_cost_cell = unit_cost_cells[0]
    else:
        unit_cost_cell = "0"
    approved_unit_price = pd.to_numeric(
        str(ws[unit_price_cell].value or "")
        .replace("$", "")
        .replace(",", "")
        .strip(),
        errors="coerce"
    ) if unit_price_cell else pd.NA
    customer_unit_cost = pd.NA
    if (
        unit_price_cell
        and approved_amount_cell
        and claimed_cell
        and unit_cost_cells
    ):
        customer_unit_cost = next(
            (
                value
                for value in (
                    pd.to_numeric(
                        str(ws[cell].value or "")
                        .replace("$", "")
                        .replace(",", "")
                        .strip(),
                        errors="coerce"
                    )
                    for cell in unit_cost_cells
                )
                if not pd.isna(value)
            ),
            pd.NA
        )
    denied_amount_before_formula = pd.to_numeric(
        str(ws[denied_cell].value or "")
        .replace("$", "")
        .replace(",", "")
        .strip(),
        errors="coerce"
    ) if denied_cell else 0
    customer_comment = str(ws[comment_cell].value or "") if comment_cell else ""
    matching_customer_price = (
        not pd.isna(approved_unit_price)
        and not pd.isna(customer_unit_cost)
        and round_money(approved_unit_price) == round_money(customer_unit_cost)
        and (pd.isna(denied_amount_before_formula) or denied_amount_before_formula == 0)
        and "denied" not in customer_comment.casefold()
        and bool(claimed_cell)
    )
    if unit_price_cell and quantity_cell and approved_amount_cell:
        if matching_customer_price:
            ws[approved_amount_cell] = ws[claimed_cell].value
        else:
            ws[approved_amount_cell] = (
                f'=ROUND({unit_price_cell}*{quantity_cell},2)'
            )
    if (
        unit_price_cell
        and quantity_cell
        and claimed_cell
        and not pd.isna(approved_unit_price)
        and not pd.isna(customer_unit_cost)
        and unit_cost_cells
    ):
        if (
            (pd.isna(denied_amount_before_formula) or denied_amount_before_formula == 0)
            and "denied" not in customer_comment.casefold()
        ):
            original_price = float(approved_unit_price)
            if len(unit_cost_cells) > 1:
                customer_price = (
                    f'IF({unit_cost_cells[0]}<>"",{unit_cost_cells[0]},'
                    f'IF({unit_cost_cells[1]}<>"",{unit_cost_cells[1]},'
                    f'{original_price}))'
                )
            elif unit_cost_cells:
                customer_price = (
                    f'IF({unit_cost_cells[0]}<>"",'
                    f'{unit_cost_cells[0]},{original_price})'
                )
            else:
                customer_price = str(original_price)
            formula = (
                f'=IF(AND({quantity_cell}>0,'
                f'{claimed_cell}<>"",'
                f'{claimed_cell}<ROUND({original_price}*{quantity_cell},2),'
                f'{customer_price}<>""),'
                f'{customer_price},{original_price})'
            )
    if unit_price_cell and denied_cell:
        claimed_value = claimed_cell if claimed_cell else '""'
        denied_amount_before_formula = pd.to_numeric(
            str(ws[denied_cell].value or "")
            .replace("$", "")
            .replace(",", "")
            .strip(),
            errors="coerce"
        )
        denied_conditions = [
            f'{unit_price_cell}=0',
            f'ISNUMBER(SEARCH("Denied",{comment_cell}))'
            if comment_cell
            else "FALSE",
            policy_denial_test
        ]
        if (
            not pd.isna(denied_amount_before_formula)
            and denied_amount_before_formula > 0
        ):
            denied_conditions.append("TRUE")
        ws[denied_cell] = (
              f'=IF({unit_price_cell}=0,{claimed_value},0)'
        )
    if unit_price_cell and variance_cell and approved_amount_cell and denied_cell:
        claimed_value = claimed_cell if claimed_cell else "0"
        ws[variance_cell] = (
           f'=IF({unit_price_cell}={unit_cost_cell},0,'
    f'IF({denied_cell}=0,'
    f'({claimed_value}-{approved_amount_cell}),(0)))'
        )


 # Lifestar vs Customer = Unit Price approved by Lifestar - Unit Cost
    lifestar_vs_customer_cell = excel_cell(
        "Lifestar vs Customer", row_index
    )
    if lifestar_vs_customer_cell and unit_price_cell and unit_cost_cell:
          ws[lifestar_vs_customer_cell] = (
              f'=ROUND({unit_price_cell}-{unit_cost_cell},2)'
          )
   # Total Approved vs Claimed
    total_approved_vs_claimed_cell = excel_cell(
        "Total Approved vs Claimed", row_index
    )

    if (
        total_approved_vs_claimed_cell
        and approved_amount_cell
        and claimed_cell
    ):
        ws[total_approved_vs_claimed_cell] = (
            f'=ROUND({approved_amount_cell}-{claimed_cell},2)'
        )
    # Concatenate = SAP NDC + LOT#
    concatenate_cell = excel_cell("Concatenate", row_index)
    sap_ndc_cell = excel_cell("SAP NDC", row_index)
    lot_cell = excel_cell("LOT#", row_index)

    if concatenate_cell and sap_ndc_cell and lot_cell:
        ws[concatenate_cell] = (
            f'=CONCATENATE({sap_ndc_cell},{lot_cell})'
        )
    date_check_cell = excel_cell("Date Check", row_index)
    sap_expiry_cell = excel_cell("SAP Expiry Date", row_index)
    pdf_expiry_cell = excel_cell("EXP.DATE", row_index)
    if date_check_cell and sap_expiry_cell and pdf_expiry_cell:
        ws[date_check_cell] = (
            f'={sap_expiry_cell}={pdf_expiry_cell}'
        )
    six_month_cell = excel_cell(
        "6 Months Expiry Check (this should be positive)", row_index
    )
    twelve_month_cell = excel_cell(
        "12 months Expiry Check (this should be negative)", row_index
    )

    # Expiry checks
    six_month_cell = excel_cell(
        "6 Months Expiry Check (this should be positive)", row_index
    )
    twelve_month_cell = excel_cell(
        "12 months Expiry Check (this should be negative)", row_index
    )

    sap_expiry_value = (
        str(ws[sap_expiry_cell].value or "").strip().upper()
        if sap_expiry_cell
        else ""
    )
    if sap_expiry_value in {"", "#N/A", "#N/A"}:
        if six_month_cell:
            ws[six_month_cell] = "#N/A"
        if twelve_month_cell:
            ws[twelve_month_cell] = "#N/A"
    else:
        if six_month_cell and sap_expiry_cell and plus_180_cell:
            ws[six_month_cell] = (
                f'=${plus_180_cell[0]}$1-{sap_expiry_cell}'
            )

        if twelve_month_cell and sap_expiry_cell and minus_365_cell:
            ws[twelve_month_cell] = (
                f"=${minus_365_cell[0]}$1-{sap_expiry_cell}"
            )
def sum_formula_for_rows(column_letter, row_indices):
    if not row_indices:
        return "=0"
    ranges = []
    first = previous = row_indices[0]
    for row_index in row_indices[1:]:
        if row_index == previous + 1:
            previous = row_index
            continue
        ranges.append(
            f"{column_letter}{first}:{column_letter}{previous}"
            if first != previous else f"{column_letter}{first}"
        )
        first = previous = row_index
    ranges.append(
        f"{column_letter}{first}:{column_letter}{previous}"
        if first != previous else f"{column_letter}{first}"
    )
    return f"=SUM({','.join(ranges)})"

for row_index in total_excel_rows:
    for header in (
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ):
        column_letter = column_letters.get(header)
        if column_letter:
            ws[f"{column_letter}{row_index}"] = sum_formula_for_rows(
                column_letter, product_excel_rows
            )
for row_index in subtotal_excel_rows:
    for header in (
        "Quantity",
        "Amount approved by Lifestar",
        "Denied",
        "Price Variance"
    ):
        column_letter = column_letters.get(header)
        if not column_letter:
            continue
        if header == "Quantity" and total_excel_rows:
            ws[f"{column_letter}{row_index}"] = (
                f"={column_letter}{total_excel_rows[0]}"
            )
            continue
        if header == "Price Variance":
            ws[f"{column_letter}{row_index}"] = sum_formula_for_rows(
                column_letter, product_excel_rows
            )
            continue
        component_rows = [
            candidate
            for candidate in range(3, row_index)
            if candidate in total_excel_rows
            or str(
                ws.cell(row=candidate, column=description_column).value or ""
            ).strip().casefold() in {"processing fee", "rounding off"}
        ] if description_column is not None else []
        if component_rows:
            ws[f"{column_letter}{row_index}"] = sum_formula_for_rows(
                column_letter, component_rows
            )
for worksheet in wb.worksheets:
    worksheet_headers = {
        str(cell.value).strip(): cell.column
        for cell in worksheet[2]
        if cell.value is not None
    }
    worksheet_description_column = worksheet_headers.get("DESCRIPTION")
    worksheet_ndc_column = worksheet_headers.get("NDC/UPC")
    if worksheet_description_column is None or worksheet_ndc_column is None:
        continue
    worksheet_product_rows = []
    worksheet_total_rows = []
    for row_index in range(3, worksheet.max_row + 1):
        description = str(
            worksheet.cell(
                row=row_index,
                column=worksheet_description_column
            ).value or ""
        ).strip().upper()
        if description in {"TOTAL", "TOTAL APPROVED AMOUNT"}:
            worksheet_total_rows.append(row_index)
        ndc_value = worksheet.cell(
            row=row_index,
            column=worksheet_ndc_column
        ).value
        ndc_digits = re.sub(r"\D", "", str(ndc_value or ""))
        if len(ndc_digits) in {10, 11, 12, 13}:
            worksheet_product_rows.append(row_index)
    for row_index in worksheet_total_rows:
        description = str(
            worksheet.cell(
                row=row_index,
                column=worksheet_description_column
            ).value or ""
        ).strip().casefold()
        for header in (
            "Quantity",
            "Amount approved by Lifestar",
            "Denied",
            "Price Variance"
        ):
            column = worksheet_headers.get(header)
            if column is not None:
                column_letter = worksheet.cell(
                    row=2,
                    column=column
                ).column_letter
                if (
                    description == "total approved amount"
                    and header in {
                        "Amount approved by Lifestar",
                        "Denied"
                    }
                ):
                    component_rows = [
                        candidate
                        for candidate in range(3, row_index)
                        if str(
                            worksheet.cell(
                                row=candidate,
                                column=worksheet_description_column
                            ).value or ""
                        ).strip().casefold() in {
                            "total",
                            "processing fee",
                            "rounding off"
                        }
                    ]
                    component_descriptions = {
                        str(
                            worksheet.cell(
                                row=candidate,
                                column=worksheet_description_column
                            ).value or ""
                        ).strip().casefold()
                        for candidate in component_rows
                    }
                    if {
                        "total",
                        "processing fee"
                    }.issubset(component_descriptions):
                        worksheet[f"{column_letter}{row_index}"] = (
                            sum_formula_for_rows(
                                column_letter,
                                component_rows
                            )
                        )
                        continue
                worksheet[f"{column_letter}{row_index}"] = (
                    sum_formula_for_rows(
                        column_letter,
                        worksheet_product_rows
                    )
                )
quantity_column_letter = column_letters.get("Quantity")
if quantity_column_letter:
    for row_index in range(3, ws.max_row + 1):
        ws[f"{quantity_column_letter}{row_index}"].number_format = "0.0000"
# Keep NDC text black unless its own row has a denial comment.
comments_column = header_columns.get("Customer Comments")
for row_index in range(3, ws.max_row + 1):
    row_comment = (
        str(ws.cell(row=row_index, column=comments_column).value or "").strip()
        if comments_column is not None
        else ""
    )
    if ndc_column is not None:
        ndc_cell = ws.cell(row=row_index, column=ndc_column)
        ndc_font = copy(ndc_cell.font)
        ndc_font.color = (
            "FFFF0000"
            if "denied" in row_comment.casefold()
            else "FF000000"
        )
        ndc_cell.font = ndc_font
# Mark missing lookup/check data on product rows without replacing populated values.
missing_data_headers = {
    "SAP EXPIRY DATE",
    "DATE CHECK",
    "6 MONTHS EXPIRY CHECK (THIS SHOULD BE POSITIVE)",
    "12 MONTHS EXPIRY CHECK (THIS SHOULD BE NEGATIVE)",
    "GENERAL SALES VERIFICATION",
    "CENCORA SALES VERIFICATION",
    "OTB SALES",
    "OTB SALES FOR THIS ROWS"
}
missing_data_columns = [
    column
    for header, column in header_columns.items()
    if header.strip().upper() in missing_data_headers
]
for row_index in product_excel_rows:
    for column in missing_data_columns:
        cell = ws.cell(row=row_index, column=column)
        if cell.value is None or not str(cell.value).strip():
            cell.value = "#N/A"
# Highlight #N/A in the requested expiry fields, including formula results.
expiry_check_headers = {
    "SAP EXPIRY DATE",
    "DATE CHECK",
    "6 MONTHS EXPIRY CHECK (THIS SHOULD BE POSITIVE)",
    "12 MONTHS EXPIRY CHECK (THIS SHOULD BE NEGATIVE)"
}
for header, column in header_columns.items():
    if header.strip().upper() not in expiry_check_headers:
        continue
    column_letter = ws.cell(row=2, column=column).column_letter
    if ws.max_row >= 3:
        ws.conditional_formatting.add(
            f"{column_letter}3:{column_letter}{ws.max_row}",
            FormulaRule(
                formula=[f'{column_letter}3="#N/A"'],
                font=Font(color="FFFF0000")
            )
        )
    for row_index in product_excel_rows:
        cell = ws.cell(row=row_index, column=column)
        if str(cell.value or "").strip().upper() == "#N/A":
            cell_font = copy(cell.font)
            cell_font.color = "FFFF0000"
            cell.font = cell_font
tracker_metadata_sheet = wb.create_sheet("_TrackerMetadata")
tracker_metadata_sheet["A1"] = tracker_approved_total
tracker_metadata_sheet["A1"].number_format = "$#,##0.00"
tracker_metadata_sheet.sheet_state = "veryHidden"
wb.calculation.calcMode = "auto"
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
wb.save(excel_path)
print(f"Saved with metadata header: {excel_path}")
fallback_export_state = None