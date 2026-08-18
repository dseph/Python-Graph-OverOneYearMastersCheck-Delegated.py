# Python-Graph-OverOneYearMastersCheck-Delegated.py

"""Find delegated-user calendar masters that span over one year or have no end.

Uses Microsoft's Graph Command Line Tools public client with OAuth device-code flow.
The signed-in user must be allowed to consent to the Calendars.Read delegated scope.
No application registration, client secret, or third-party Python package is required.

This script intentionally queries /me/events and never uses calendarView. The /events
endpoint returns calendar master records without expanding recurring occurrences.
"""

from __future__ import annotations

import csv
import json
import sys
import time
import webbrowser
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen


MICROSOFT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
TENANT = "organizations"
SCOPES = "https://graph.microsoft.com/Calendars.Read"
GRAPH_BASE_URI = "https://graph.microsoft.com/v1.0"
PAGE_SIZE = 500
OUTPUT_PATH = Path(__file__).resolve().parent / "OverOneYearMastersCheck.CSV"
CSV_FIELDS = [
    "MasterEventId",
    "ICalUid",
    "Organizer",
    "Subject",
    "StartTime",
    "EndTime",
    "CreatedDateTime",
]

JsonObject = dict[str, Any]


def log(message: str) -> None:
    print(message, flush=True)


def decode_json(payload: bytes, source: str) -> JsonObject:
    try:
        result = json.loads(payload.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise RuntimeError(f"Expected a JSON response from {source}") from error
    if not isinstance(result, dict):
        raise RuntimeError(f"Expected a JSON object from {source}")
    return result


def post_oauth_form(uri: str, values: dict[str, str]) -> JsonObject:
    request = Request(
        uri,
        data=urlencode(values).encode("ascii"),
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urlopen(request, timeout=120) as response:
            return decode_json(response.read(), uri)
    except HTTPError as error:
        return decode_json(error.read(), uri)
    except URLError as error:
        raise RuntimeError(f"OAuth request failed: {error.reason}") from error


def get_delegated_access_token() -> str:
    authority = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0"
    device_response = post_oauth_form(
        f"{authority}/devicecode",
        {"client_id": MICROSOFT_CLIENT_ID, "scope": SCOPES},
    )
    device_code = device_response.get("device_code")
    user_code = device_response.get("user_code")
    verification_uri = device_response.get("verification_uri")
    verification_uri_complete = device_response.get("verification_uri_complete")
    if not all(isinstance(value, str) and value for value in (device_code, user_code, verification_uri)):
        detail = device_response.get("error_description") or device_response
        raise RuntimeError(f"Device-code request failed: {detail}")

    sign_in_uri = (
        verification_uri_complete
        if isinstance(verification_uri_complete, str) and verification_uri_complete
        else verification_uri
    )
    log(str(device_response.get("message") or f"Open {verification_uri} and enter code {user_code}."))
    if not webbrowser.open(sign_in_uri):
        log(f"Open this URL to sign in: {sign_in_uri}")

    expires_in = int(device_response.get("expires_in") or 900)
    interval = max(int(device_response.get("interval") or 5), 1)
    expires_at = datetime.now(timezone.utc).timestamp() + expires_in
    token_uri = f"{authority}/token"

    while datetime.now(timezone.utc).timestamp() < expires_at:
        time.sleep(interval)
        token_response = post_oauth_form(
            token_uri,
            {
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": MICROSOFT_CLIENT_ID,
                "device_code": device_code,
            },
        )
        access_token = token_response.get("access_token")
        if isinstance(access_token, str) and access_token:
            return access_token

        error_code = str(token_response.get("error") or "")
        if error_code == "authorization_pending":
            continue
        if error_code == "slow_down":
            interval += 5
            continue
        detail = token_response.get("error_description") or error_code or token_response
        raise RuntimeError(f"Delegated sign-in failed: {detail}")

    raise RuntimeError("Delegated sign-in timed out before authentication completed.")


def graph_get(uri: str, access_token: str, maximum_attempts: int = 5) -> JsonObject:
    transient_statuses = {429, 500, 502, 503, 504}
    for attempt in range(1, maximum_attempts + 1):
        request = Request(
            uri,
            headers={
                "Authorization": f"Bearer {access_token}",
                "Accept": "application/json",
                "Prefer": f"odata.maxpagesize={PAGE_SIZE}",
            },
            method="GET",
        )
        try:
            with urlopen(request, timeout=120) as response:
                return decode_json(response.read(), uri)
        except HTTPError as error:
            if error.code not in transient_statuses or attempt == maximum_attempts:
                detail = error.read().decode("utf-8", errors="replace")
                raise RuntimeError(
                    f"Graph request failed with HTTP {error.code}: {detail}"
                ) from error
            retry_after = error.headers.get("Retry-After")
            delay = int(retry_after) if retry_after and retry_after.isdigit() else min(2**attempt, 30)
            log(
                f"Graph returned HTTP {error.code}; retrying in {delay} seconds "
                f"(attempt {attempt} of {maximum_attempts})."
            )
            time.sleep(delay)
        except URLError as error:
            if attempt == maximum_attempts:
                raise RuntimeError(f"Graph request failed: {error.reason}") from error
            delay = min(2**attempt, 30)
            log(
                f"Graph request failed: {error.reason}; retrying in {delay} seconds "
                f"(attempt {attempt} of {maximum_attempts})."
            )
            time.sleep(delay)

    raise RuntimeError(f"Graph request failed after {maximum_attempts} attempts: {uri}")


def iter_master_events(access_token: str) -> Iterator[JsonObject]:
    selected_fields = (
        "id,iCalUId,organizer,subject,start,end,createdDateTime,type,recurrence"
    )
    query = urlencode({"$select": selected_fields, "$top": PAGE_SIZE})
    next_uri: str | None = f"{GRAPH_BASE_URI}/me/events?{query}"
    page_number = 0

    while next_uri:
        page_number += 1
        log(f"Reading master event page {page_number}...")
        response = graph_get(next_uri, access_token)
        items = response.get("value")
        if not isinstance(items, list):
            raise RuntimeError("Graph response 'value' property was not an array.")
        for event in items:
            if isinstance(event, dict) and event.get("type") in {
                "seriesMaster",
                "singleInstance",
            }:
                yield event
        next_link = response.get("@odata.nextLink")
        next_uri = next_link if isinstance(next_link, str) and next_link else None


def parse_graph_datetime(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None


def add_one_year(value: datetime) -> datetime:
    try:
        return value.replace(year=value.year + 1)
    except ValueError:
        return value.replace(month=2, day=28, year=value.year + 1)


def recurrence_range(event: JsonObject) -> JsonObject | None:
    recurrence = event.get("recurrence")
    if not isinstance(recurrence, dict):
        return None
    range_value = recurrence.get("range")
    return range_value if isinstance(range_value, dict) else None


def recurrence_has_no_end(event: JsonObject) -> bool:
    range_value = recurrence_range(event)
    if range_value is None:
        return False
    if str(range_value.get("type") or "").casefold() == "noend":
        return True
    end_date = parse_graph_datetime(range_value.get("endDate"))
    return end_date is None or end_date.date() == datetime.min.date()


def event_boundaries(event: JsonObject) -> tuple[datetime | None, datetime | None]:
    range_value = recurrence_range(event)
    if range_value is not None:
        return (
            parse_graph_datetime(range_value.get("startDate")),
            parse_graph_datetime(range_value.get("endDate")),
        )

    start = event.get("start")
    end = event.get("end")
    start_value = start.get("dateTime") if isinstance(start, dict) else None
    end_value = end.get("dateTime") if isinstance(end, dict) else None
    return parse_graph_datetime(start_value), parse_graph_datetime(end_value)


def event_matches(event: JsonObject) -> bool:
    if recurrence_has_no_end(event):
        return True
    start, end = event_boundaries(event)
    return bool(start and end and end > add_one_year(start))


def graph_datetime_text(value: Any) -> str:
    if not isinstance(value, dict) or not value.get("dateTime"):
        return ""
    date_time = str(value["dateTime"])
    time_zone = str(value.get("timeZone") or "")
    return f"{date_time} [{time_zone}]" if time_zone else date_time


def boundary_text(event: JsonObject, boundary: str) -> str:
    range_value = recurrence_range(event)
    if range_value is not None:
        if boundary == "End" and recurrence_has_no_end(event):
            return ""
        date_key = "startDate" if boundary == "Start" else "endDate"
        date_text = str(range_value.get(date_key) or "")
        time_value = event.get("start" if boundary == "Start" else "end")
        if isinstance(time_value, dict) and time_value.get("dateTime"):
            time_parts = str(time_value["dateTime"]).split("T", 1)
            if len(time_parts) == 2:
                zone = str(time_value.get("timeZone") or "")
                result = f"{date_text}T{time_parts[1]}" if date_text else ""
                return f"{result} [{zone}]" if result and zone else result
        return date_text
    return graph_datetime_text(event.get("start" if boundary == "Start" else "end"))


def organizer_text(event: JsonObject) -> str:
    organizer = event.get("organizer")
    if not isinstance(organizer, dict):
        return ""
    email_address = organizer.get("emailAddress")
    if not isinstance(email_address, dict):
        return ""
    name = str(email_address.get("name") or "")
    address = str(email_address.get("address") or "")
    if name and address:
        return f"{name} <{address}>"
    return address or name


def csv_safe(value: Any) -> str:
    text = str(value or "")
    if text.startswith(("=", "+", "-", "@")):
        return f"'{text}"
    return text


def event_row(event: JsonObject) -> dict[str, str]:
    return {
        "MasterEventId": csv_safe(event.get("id")),
        "ICalUid": csv_safe(event.get("iCalUId")),
        "Organizer": csv_safe(organizer_text(event)),
        "Subject": csv_safe(event.get("subject")),
        "StartTime": csv_safe(boundary_text(event, "Start")),
        "EndTime": csv_safe(boundary_text(event, "End")),
        "CreatedDateTime": csv_safe(event.get("createdDateTime")),
    }


def write_csv(rows: list[dict[str, str]]) -> None:
    with OUTPUT_PATH.open("w", encoding="utf-8-sig", newline="") as output_file:
        writer = csv.DictWriter(
            output_file,
            fieldnames=CSV_FIELDS,
            quoting=csv.QUOTE_ALL,
        )
        writer.writeheader()
        writer.writerows(rows)


def main() -> int:
    try:
        log("Starting Microsoft Graph delegated device sign-in...")
        access_token = get_delegated_access_token()
        rows = [
            event_row(event)
            for event in iter_master_events(access_token)
            if event_matches(event)
        ]
        rows.sort(key=lambda row: (row["Subject"].casefold(), row["MasterEventId"]))
        write_csv(rows)
        log(f"Matched master events: {len(rows)}")
        log(f"CSV written to: {OUTPUT_PATH}")
        return 0
    except (OSError, RuntimeError, ValueError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
