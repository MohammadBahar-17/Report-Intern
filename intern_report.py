from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook


def is_true(value: object) -> bool:
    return value is True or value == "Y"


def main() -> int:
    workbook_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("intern.xlsx")

    if not workbook_path.exists():
        print(f"File not found: {workbook_path}")
        return 1

    workbook = load_workbook(workbook_path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    rows = [row for row in rows if any(value is not None and value != "" for value in row)]

    if not rows:
        print("The workbook does not contain any data.")
        return 0

    header = rows[0]
    data_rows = rows[1:]

    column_index = {name: header.index(name) for name in header if name is not None}

    person_email_count = sum(1 for row in data_rows if is_true(row[column_index["Person Email"]]))
    simera_support_count = sum(1 for row in data_rows if is_true(row[column_index["Simera Support"]]))
    email_sent_total = person_email_count + simera_support_count

    email_response_count = sum(
        1
        for row in data_rows
        if is_true(row[column_index["Person Email"]]) and is_true(row[column_index["Respond"]])
    )

    videos_count = sum(1 for row in data_rows if row[column_index["video"]] == "Y")
    linkedin_profiles_count = sum(1 for row in data_rows if row[column_index["LinkedIn"]] not in (None, ""))
    whatsapp_messages_count = sum(1 for row in data_rows if is_true(row[column_index["WhatsApp"]]))
    whatsapp_response_count = sum(
        1
        for row in data_rows
        if is_true(row[column_index["WhatsApp"]]) and is_true(row[column_index["Respond"]])
    )
    total_candidates_profile = len(data_rows)

    print(f"Workbook: {workbook_path.name}")
    print(f"Total candidates profile: {total_candidates_profile}")
    print(f"Emails sent: {email_sent_total}  (Person Email: {person_email_count} + Simera Support: {simera_support_count})")
    print(f"Email response: {email_response_count}")
    print(f"Videos: {videos_count}")
    print(f"LinkedIn profiles: {linkedin_profiles_count}")
    print(f"WhatsApp messages: {whatsapp_messages_count}")
    print(f"WhatsApp response: {whatsapp_response_count}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())