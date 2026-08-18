# Microsoft Graph recurring-series check

`Python-Graph-OverOneYearMastersCheck-Delegated.py` lists recurring calendar
series whose recurrence range spans more than one calendar year.

The script uses Microsoft's **Microsoft Graph Command Line Tools** public
client and OAuth device-code flow. It requests only the delegated
`Calendars.Read` scope, so no application registration, client secret, or
third-party Python package is needed. The signed-in user must be permitted to
consent to that scope.

Run it with Python 3:

```console
python3 Python-Graph-OverOneYearMastersCheck-Delegated.py
```

Follow the displayed device-login instructions. The access token is kept only
in memory.

The script intentionally pages through `/me/events` and filters for recurring
series master records. It does not use `calendarView`, which would expand
recurring series into occurrences.
