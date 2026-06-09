from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook


def is_true(value: object) -> bool:
    return value is True or value == "Y"


def is_method(value: object, expected: str) -> bool:
    return isinstance(value, str) and value.strip().lower() == expected.strip().lower()


def is_effectively_empty(value: object) -> bool:
    return value is None or value == ""


def main() -> int:
    workbook_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("intern.xlsx")

    if not workbook_path.exists():
        print(f"File not found: {workbook_path}")
        return 1

    workbook = load_workbook(workbook_path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    all_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    non_empty_rows = [row for row in all_rows if any(not is_effectively_empty(value) for value in row)]

    if not non_empty_rows:
        print("The workbook does not contain any data.")
        return 0

    header = non_empty_rows[0]
    data_rows = non_empty_rows[1:]

    column_index = {name: header.index(name) for name in header if name is not None}

    person_email_count = sum(1 for row in data_rows if is_true(row[column_index["Person Email"]]))
    simera_support_count = sum(1 for row in data_rows if is_true(row[column_index["Simera Support"]]))
    email_sent_total = person_email_count + simera_support_count

    email_response_count = sum(1 for row in data_rows if is_method(row[column_index["Respond Method"]], "Personal Email"))

    videos_count = sum(1 for row in data_rows if row[column_index["video"]] == "Y")
    linkedin_profiles_count = sum(1 for row in data_rows if row[column_index["LinkedIn"]] not in (None, ""))
    whatsapp_messages_count = sum(1 for row in data_rows if is_true(row[column_index["WhatsApp"]]))
    whatsapp_response_count = sum(1 for row in data_rows if is_method(row[column_index["Respond Method"]], "WhatsApped"))
    total_candidates_profile = len(data_rows)

    print(f"emails sent: {email_sent_total}")
    print(f"email response: {email_response_count}")
    print(f"Videos: {videos_count}")
    print(f"linkedin profiles: {linkedin_profiles_count}")
    print(f"whatsapp massages: {whatsapp_messages_count}")
    print(f"Whatsapp response: {whatsapp_response_count}")
    print(f"total candidates profile: {total_candidates_profile}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())