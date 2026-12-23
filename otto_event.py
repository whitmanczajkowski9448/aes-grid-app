"""Public OTTO EVENT (formerly SportWrench) schedule adapter.

The public court grid sends GraphQL queries to events.ottoevent.ai. OTTO's
secs_start/secs_end represent tournament wall-clock time encoded as UTC, not
UTC instants for the venue. Convert them to the grid's display timezone so the
existing workbook generator prints the same local times as the public grid.
"""
from collections import defaultdict
from datetime import date, datetime, time, timedelta, timezone
import hashlib
import re
from urllib.parse import unquote, urlparse
from zoneinfo import ZoneInfo

import requests


OTTO_PUBLIC_URL = "https://events.ottoevent.ai"
OTTO_GRAPHQL = f"{OTTO_PUBLIC_URL}/api/esw/graphql"
OTTO_HOSTS = {
    "events.ottoevent.ai", "eventslegacy.ottoevent.ai",
    "events.sportwrench.com", "ottoevent.ai", "www.ottoevent.ai",
    "sportwrench.com", "www.sportwrench.com",
}

# The query names and fields below are used by the public event schedule site.
EVENT_QUERY = """
query EventOverview($eswId: ID!, $withSchedule: Boolean = true) {
  event(id: $eswId) {
    id long_name city state schedule_published days legacy_scheduler
    locations { location_name }
  }
  divisions(eventKey: $eswId) @include(if: $withSchedule) {
    division_id name short_name teams_count
    matches_time_ranges { day start_time end_time }
  }
}
"""
COURTS_QUERY = """
query Courts($eswId: ID!) {
  courts(eventKey: $eswId) { uuid name short_name }
}
"""
MATCHES_QUERY = """
query RangeMatches($eswId: ID!, $after: String!, $before: String!, $divisionId: ID) {
  dayRangeMatches(eventKey: $eswId after: $after before: $before divisionId: $divisionId) {
    items {
      match_id court_id division_id division_name is_tb match_name
      secs_start secs_end
      results { sets }
      external { team_display_name opponent_display_name ref_team_display_name }
    }
    filter_info { is_filtered }
  }
}
"""

# Used when OTTO does not publish a division color through its public queries.
DIVISION_COLORS = (
    "#F4B8B4", "#B9D9F2", "#C2E9BF", "#E7C6EE", "#F8D9A5",
    "#B8E5E3", "#D4D4F6", "#F3CBE0", "#C9DFAD", "#F9EDAA",
    "#BDD5DD", "#EFC9AE", "#D4BDE8", "#C7E8D6", "#BFD4FC",
    "#F6C4C8", "#D5E7AA", "#E6D5C3", "#BFE3F4", "#E2C3D7",
    "#FCDFCB", "#B7E6C9", "#D9DAF0", "#F2E0C0",
)


def extract_otto_event_key(user_input: str) -> str:
    """Accept public OTTO event/court-grid links, legacy links, or a raw ESW key."""
    value = (user_input or "").strip()
    if not value:
        return ""
    if any(value.lower().startswith(host + "/") for host in OTTO_HOSTS):
        value = "https://" + value
    parsed = urlparse(value)
    if parsed.scheme or parsed.netloc:
        if parsed.scheme not in ("http", "https") or parsed.hostname not in OTTO_HOSTS:
            raise ValueError("Enter a public OTTO EVENT or SportWrench event URL.")
        # Legacy links use a fragment route: /#/events/<key>/...
        parts = [unquote(part) for part in (parsed.fragment or parsed.path).split("/") if part]
        if not any(marker in parts for marker in ("event", "events")):
            parts = [unquote(part) for part in parsed.path.split("/") if part]
        for marker in ("event", "events"):
            if marker in parts:
                idx = parts.index(marker)
                if idx + 1 < len(parts):
                    value = parts[idx + 1]
                    break
        else:
            raise ValueError("The OTTO EVENT URL does not contain an event key.")
    if not re.fullmatch(r"[A-Za-z0-9_-]{3,64}", value):
        raise ValueError("Invalid OTTO EVENT key. Paste an event or court-grid URL.")
    if value.lower() in {"current", "future", "past", "events", "event"}:
        raise ValueError("Open a specific OTTO EVENT tournament, then copy its URL.")
    return value


def otto_graphql(operation: str, query: str, variables: dict) -> dict:
    """Read a public OTTO query. Do not require account credentials or cookies."""
    key = variables.get("eswId", "")
    headers = {
        "Accept": "application/json",
        "Content-Type": "application/json",
        "Origin": OTTO_PUBLIC_URL,
        "Referer": f"{OTTO_PUBLIC_URL}/event/{key}",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    }
    try:
        response = requests.post(
            OTTO_GRAPHQL,
            json={"operationName": operation, "query": query, "variables": variables},
            headers=headers,
            timeout=(10, 45),
        )
        response.raise_for_status()
    except requests.exceptions.HTTPError as exc:
        status = exc.response.status_code if exc.response is not None else "unknown"
        raise RuntimeError(f"OTTO EVENT returned HTTP {status} for {operation}.") from exc
    except requests.exceptions.RequestException as exc:
        raise RuntimeError(f"Could not connect to OTTO EVENT ({operation}): {exc}") from exc

    try:
        payload = response.json()
    except ValueError as exc:
        raise RuntimeError(f"OTTO EVENT returned a non-JSON response for {operation}.") from exc
    if not isinstance(payload, dict):
        raise RuntimeError(f"Unexpected OTTO EVENT response for {operation}.")
    if payload.get("errors"):
        errors = payload["errors"]
        messages = "; ".join(str(error.get("message", "Unknown error")) for error in errors if isinstance(error, dict))
        raise RuntimeError(f"OTTO EVENT {operation}: {messages or 'GraphQL error'}")
    data = payload.get("data")
    if not isinstance(data, dict):
        raise RuntimeError(f"OTTO EVENT returned no data for {operation}.")
    return data


def _wall_clock_date(value) -> date:
    """The public event overview exposes ISO date strings."""
    return date.fromisoformat(str(value)[:10])


def _division_color(name: str, index: int | None = None) -> str:
    if index is None:
        index = int(hashlib.sha256(name.casefold().encode()).hexdigest()[:8], 16)
    return DIVISION_COLORS[index % len(DIVISION_COLORS)]


def get_otto_event_info(event_key: str) -> dict:
    """Return event metadata in the grid generator's common event schema."""
    result = otto_graphql("EventOverview", EVENT_QUERY, {"eswId": event_key, "withSchedule": True})
    event = result.get("event")
    if not isinstance(event, dict) or not event.get("long_name"):
        raise RuntimeError(f"OTTO EVENT could not find event {event_key}. Check the event link.")
    if event.get("schedule_published") is False:
        raise RuntimeError(f"The schedule for {event['long_name']} has not been published yet.")
    raw_divisions = result.get("divisions")
    if not isinstance(raw_divisions, list):
        raise RuntimeError(f"OTTO EVENT did not return divisions for {event['long_name']}.")

    days = set()
    for value in event.get("days") or []:
        try:
            days.add(_wall_clock_date(value))
        except (ValueError, TypeError):
            continue
    for division in raw_divisions:
        for interval in division.get("matches_time_ranges") or []:
            try:
                days.add(_wall_clock_date(interval.get("day")))
            except (ValueError, TypeError):
                continue
    if not days:
        raise RuntimeError(f"OTTO EVENT did not return schedule dates for {event['long_name']}.")
    sorted_days = sorted(days)

    divisions = []
    for i, division in enumerate(sorted(raw_divisions, key=lambda d: (str(d.get("name") or ""), str(d.get("division_id") or "")))):
        division_id = division.get("division_id")
        if division_id is None:
            continue
        name = str(division.get("name") or division.get("short_name") or division_id)
        divisions.append({
            "DivisionId": str(division_id),
            "Name": name,
            "CodeAlias": division.get("short_name") or name,
            "TeamCount": division.get("teams_count") or 0,
            "ColorHex": _division_color(name, i),
        })

    courts_result = otto_graphql("Courts", COURTS_QUERY, {"eswId": event_key})
    raw_courts = courts_result.get("courts")
    if not isinstance(raw_courts, list):
        raise RuntimeError(f"OTTO EVENT did not return court names for {event['long_name']}.")
    court_names = {
        str(court["uuid"]): str(court.get("name") or court.get("short_name") or court["uuid"])
        for court in raw_courts if court.get("uuid") is not None
    }
    venue_names = [str(loc.get("location_name")) for loc in (event.get("locations") or []) if loc.get("location_name")]
    location = "; ".join(dict.fromkeys(venue_names))
    if not location:
        location = ", ".join(str(part) for part in (event.get("city"), event.get("state")) if part)

    return {
        "Name": event["long_name"],
        "Location": location,
        "StartDate": sorted_days[0].isoformat(),
        "EndDate": sorted_days[-1].isoformat(),
        "Divisions": divisions,
        "OttoCourtNames": court_names,
        "OttoScheduleDays": [day.isoformat() for day in sorted_days],
    }


def _wall_clock(value) -> datetime:
    """Decode OTTO's seconds-since-epoch wall-clock representation."""
    numeric = float(value)
    if abs(numeric) >= 100_000_000_000:
        numeric /= 1000
    return datetime.fromtimestamp(numeric, tz=timezone.utc).replace(tzinfo=None)


def _grid_ms(wall: datetime, grid_timezone: str) -> int:
    return int(wall.replace(tzinfo=ZoneInfo(grid_timezone)).timestamp() * 1000)


def _iso_range(value: datetime) -> str:
    return value.isoformat(timespec="milliseconds") + "Z"


def get_otto_match_info(event_key: str, event_date: date, event_info: dict, grid_timezone: str) -> dict:
    """Fetch an entire published day, translate and deduplicate its matches.

    The public UI requests ranges of several hours. Using three eight-hour
    windows covers even very early/late matches without relying on a guessed
    event start or end time, and keeps responses manageable for large events.
    """
    if event_date.isoformat() not in (event_info.get("OttoScheduleDays") or []):
        return {"CourtSchedules": []}
    courts = event_info.get("OttoCourtNames") or {}
    divisions = {str(item["DivisionId"]): item for item in event_info.get("Divisions") or []}
    midnight = datetime.combine(event_date, time())
    grouped = defaultdict(list)
    seen = set()

    for hour in (0, 8, 16):
        after = midnight + timedelta(hours=hour)
        before = after + timedelta(hours=8)
        data = otto_graphql("RangeMatches", MATCHES_QUERY, {
            "eswId": event_key,
            "after": _iso_range(after),
            "before": _iso_range(before),
            "divisionId": None,
        })
        ranges = data.get("dayRangeMatches")
        items = (ranges or {}).get("items") if isinstance(ranges, dict) else None
        if not isinstance(items, list):
            raise RuntimeError(f"OTTO EVENT did not return the match list for {event_date.isoformat()}.")
        for item in items:
            if not isinstance(item, dict):
                continue
            court_key = item.get("court_id")
            start_value = item.get("secs_start")
            if not court_key or not start_value:
                # Matches without assigned court/time do not belong in an officiating grid.
                continue
            start = _wall_clock(start_value)
            if start.date() != event_date:
                continue
            court_key = str(court_key)
            if court_key not in courts:
                raise RuntimeError(f"OTTO EVENT returned a scheduled match with an unknown court ({court_key}). Reload the event to refresh court names.")
            match_id = item.get("match_id")
            identity = str(match_id) if match_id is not None else (court_key, start, item.get("division_id"), item.get("match_name"))
            if identity in seen:
                continue
            end_value = item.get("secs_end")
            if not end_value:
                raise RuntimeError(f"OTTO EVENT match {item.get('match_name') or match_id} has a start time but no scheduled end time.")
            end = _wall_clock(end_value)
            if end <= start:
                raise RuntimeError(f"OTTO EVENT match {item.get('match_name') or match_id} has invalid scheduled start/end times.")

            division_id = str(item.get("division_id") or "")
            division = divisions.get(division_id)
            if not division:
                name = str(item.get("division_name") or "Unknown division")
                division = {"DivisionId": division_id, "Name": name, "CodeAlias": name, "ColorHex": _division_color(name)}
            external = item.get("external") or {}
            grouped[court_key].append({
                "MatchId": match_id,
                "Division": division,
                "CompleteShortName": str(item.get("match_name") or "").upper(),
                "ScheduledStartDateTime": _grid_ms(start, grid_timezone),
                # The existing AES grid represents an inclusive final millisecond.
                "ScheduledEndDateTime": _grid_ms(end, grid_timezone) - 1,
                "FirstTeamText": external.get("team_display_name") or "",
                "SecondTeamText": external.get("opponent_display_name") or "",
                "WorkTeamText": external.get("ref_team_display_name") or "",
                "HasOutcome": bool((item.get("results") or {}).get("sets")),
            })
            seen.add(identity)

    # Include court columns listed in the public event, even on quiet days.
    return {"CourtSchedules": [
        {"CourtId": court_id, "Name": name, "CourtMatches": sorted(grouped.get(court_id, []), key=lambda match: match["ScheduledStartDateTime"])}
        for court_id, name in courts.items()
    ]}
