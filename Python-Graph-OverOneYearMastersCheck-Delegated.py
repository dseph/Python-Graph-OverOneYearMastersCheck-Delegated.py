#!/usr/bin/env python3
"""Find recurring Microsoft 365 calendar series that span more than one year."""

import calendar
import json
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, timedelta


CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
SCOPE = "https://graph.microsoft.com/Calendars.Read"
DEVICE_CODE_URL = (
    "https://login.microsoftonline.com/common/oauth2/v2.0/devicecode"
)
TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
EVENTS_URL = "https://graph.microsoft.com/v1.0/me/events?" + urllib.parse.urlencode(
    {
        "$filter": "type eq 'seriesMaster'",
        "$select": "id,subject,type,start,recurrence,webLink",
        "$top": "100",
    }
)

WEEKDAYS = {
    "monday": 0,
    "tuesday": 1,
    "wednesday": 2,
    "thursday": 3,
    "friday": 4,
    "saturday": 5,
    "sunday": 6,
}


class RequestError(RuntimeError):
    """An OAuth or Microsoft Graph request failed."""


def request_json(url, data=None, headers=None):
    request = urllib.request.Request(
        url,
        data=urllib.parse.urlencode(data).encode() if data is not None else None,
        headers=headers or {},
    )
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        try:
            details = json.load(error)
            oauth_error = details.get("error")
            if isinstance(oauth_error, str):
                description = details.get("error_description")
                message = f"{oauth_error}: {description}" if description else oauth_error
            else:
                message = (oauth_error or {}).get("message")
        except (json.JSONDecodeError, AttributeError):
            message = None
        raise RequestError(message or f"HTTP {error.code} from {url}") from error
    except urllib.error.URLError as error:
        raise RequestError(f"Unable to reach {url}: {error.reason}") from error


def get_access_token():
    device_code = request_json(
        DEVICE_CODE_URL, {"client_id": CLIENT_ID, "scope": SCOPE}
    )
    print(device_code["message"], flush=True)

    interval = int(device_code.get("interval", 5))
    deadline = time.monotonic() + int(device_code["expires_in"])
    while time.monotonic() < deadline:
        time.sleep(interval)
        try:
            token = request_json(
                TOKEN_URL,
                {
                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                    "client_id": CLIENT_ID,
                    "device_code": device_code["device_code"],
                },
            )
            return token["access_token"]
        except RequestError as error:
            if "authorization_pending" in str(error):
                continue
            if "slow_down" in str(error):
                interval += 5
                continue
            raise
    raise RequestError("The device code expired before sign-in completed.")


def get_series_masters(access_token):
    url = EVENTS_URL
    headers = {"Authorization": "Bearer " + access_token}
    while url:
        parsed = urllib.parse.urlparse(url)
        if parsed.scheme != "https" or parsed.netloc != "graph.microsoft.com":
            raise RequestError("Microsoft Graph returned an unsafe pagination URL.")
        page = request_json(url, headers=headers)
        yield from page.get("value", [])
        url = page.get("@odata.nextLink")


def add_year(value):
    try:
        return value.replace(year=value.year + 1)
    except ValueError:
        return value.replace(year=value.year + 1, day=28)


def is_relative_day(candidate, days, index):
    matching_days = [
        day
        for day in range(1, calendar.monthrange(candidate.year, candidate.month)[1] + 1)
        if date(candidate.year, candidate.month, day).weekday() in days
    ]
    position = {"first": 0, "second": 1, "third": 2, "fourth": 3, "last": -1}.get(
        index
    )
    if (
        position is None
        or not matching_days
        or (position >= 0 and len(matching_days) <= position)
    ):
        return False
    return candidate.day == matching_days[position]


def is_occurrence(candidate, start, pattern):
    interval = int(pattern.get("interval", 1))
    if interval < 1:
        raise ValueError("recurrence interval must be positive")

    pattern_type = pattern.get("type")
    elapsed_days = (candidate - start).days
    elapsed_months = (candidate.year - start.year) * 12 + candidate.month - start.month
    day_names = pattern.get("daysOfWeek", [])
    try:
        days = {WEEKDAYS[name.lower()] for name in day_names}
    except (AttributeError, KeyError) as error:
        raise ValueError("recurrence contains an invalid dayOfWeek") from error

    if pattern_type == "daily":
        return elapsed_days % interval == 0
    if pattern_type == "weekly":
        first_day = WEEKDAYS.get(pattern.get("firstDayOfWeek", "sunday").lower())
        if first_day is None:
            raise ValueError("recurrence contains an invalid firstDayOfWeek")
        start_week = start - timedelta(days=(start.weekday() - first_day) % 7)
        candidate_week = candidate - timedelta(
            days=(candidate.weekday() - first_day) % 7
        )
        elapsed_weeks = (candidate_week - start_week).days // 7
        return candidate.weekday() in days and elapsed_weeks % interval == 0
    if pattern_type in ("absoluteMonthly", "relativeMonthly"):
        if elapsed_months % interval:
            return False
        if pattern_type == "absoluteMonthly":
            return candidate.day == int(pattern["dayOfMonth"])
        return is_relative_day(candidate, days, pattern.get("index"))
    if pattern_type in ("absoluteYearly", "relativeYearly"):
        if (candidate.year - start.year) % interval:
            return False
        if candidate.month != int(pattern["month"]):
            return False
        if pattern_type == "absoluteYearly":
            return candidate.day == int(pattern["dayOfMonth"])
        return is_relative_day(candidate, days, pattern.get("index"))
    raise ValueError(f"unsupported recurrence pattern: {pattern_type!r}")


def spans_more_than_one_year(event):
    recurrence = event.get("recurrence") or {}
    recurrence_range = recurrence.get("range") or {}
    start = date.fromisoformat(recurrence_range["startDate"])
    anniversary = add_year(start)
    range_type = recurrence_range.get("type")

    if range_type == "noEnd":
        return True
    if range_type == "endDate":
        return date.fromisoformat(recurrence_range["endDate"]) > anniversary
    if range_type == "numbered":
        occurrence_count = int(recurrence_range["numberOfOccurrences"])
        occurrences_in_first_year = sum(
            is_occurrence(start + timedelta(days=offset), start, recurrence["pattern"])
            for offset in range((anniversary - start).days + 1)
        )
        return occurrence_count > occurrences_in_first_year
    raise ValueError(f"unsupported recurrence range: {range_type!r}")


def main():
    try:
        access_token = get_access_token()
        matches = []
        for event in get_series_masters(access_token):
            try:
                if spans_more_than_one_year(event):
                    matches.append(event)
            except (KeyError, TypeError, ValueError) as error:
                subject = event.get("subject") or "(no subject)"
                print(f"Warning: could not evaluate {subject!r}: {error}", file=sys.stderr)

        if not matches:
            print("No recurring series spanning more than one year were found.")
            return 0

        print(f"Found {len(matches)} recurring series spanning more than one year:")
        for event in matches:
            recurrence_range = event["recurrence"]["range"]
            if recurrence_range["type"] == "numbered":
                end = f"{recurrence_range['numberOfOccurrences']} occurrences"
            else:
                end = recurrence_range.get("endDate", recurrence_range["type"])
            print(
                f"- {event.get('subject') or '(no subject)'} "
                f"({recurrence_range['startDate']} to {end})"
            )
            if event.get("webLink"):
                print(f"  {event['webLink']}")
        return 0
    except (KeyError, RequestError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nCancelled.", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
