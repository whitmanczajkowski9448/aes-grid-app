from datetime import date, datetime, timezone
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch
from zoneinfo import ZoneInfo

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest
from otto_event import extract_otto_event_key, get_otto_event_info, get_otto_match_info


HERE = Path(__file__).resolve().parent
KEY = "a9067fab8"
DAY1 = "2026-12-19"
DAY2 = "2026-12-20"
OTTO = "OTTO EVENT (SportWrench)"
AES_KEY = "PTAwMDAwNDc0NTE90"

def secs(day, hour):
    return int(datetime.fromisoformat(f"{day}T{hour}:00+00:00").timestamp())

DIVISIONS = [
    {"division_id": "36914", "name": "15U", "short_name": "15 U", "teams_count": 12, "matches_time_ranges": [{"day": DAY1, "start_time": "08:00", "end_time": "17:00"}, {"day": DAY2, "start_time": "09:00", "end_time": "16:00"}]},
    {"division_id": "36915", "name": "16U", "short_name": "16 U", "teams_count": 11, "matches_time_ranges": [{"day": DAY1, "start_time": "08:00", "end_time": "17:00"}, {"day": DAY2, "start_time": "12:00", "end_time": "16:00"}]},
]
COURTS = [{"uuid": "court-one", "name": "Ct 1", "short_name": "1"}, {"uuid": "court-three", "name": "Ct 3", "short_name": "3"}]

def match(mid, court, div, day, hour, name):
    start = secs(day, hour)
    return {
        "match_id": mid, "court_id": court, "division_id": div, "division_name": "15 U" if div == "36914" else "16 U",
        "match_name": name, "secs_start": start, "secs_end": start + 3600, "is_tb": 0,
        "external": {"team_display_name": "Team A", "opponent_display_name": "Team B", "ref_team_display_name": "Team C"},
        "results": {"sets": ["25-18", "25-22"]},
    }

MATCHES = [
    match("m1", "court-one", "36914", DAY1, "08:00", "R1AM1"),
    match("m2", "court-three", "36915", DAY1, "16:00", "R1BM1"),
    match("m3", "court-one", "36914", DAY2, "09:00", "R2GM1"),
    match("m4", "court-three", "36915", DAY2, "12:00", "R2BM1"),
    {"match_id":"unassigned", "court_id":None, "secs_start":None},
]

def response(data):
    result = Mock()
    result.json.return_value = data
    result.raise_for_status.return_value = None
    return result

def fake_otto_post(url, json, **kwargs):
    assert url == "https://events.ottoevent.ai/api/esw/graphql", url
    assert json["variables"]["eswId"] == KEY
    op = json["operationName"]
    if op == "EventOverview":
        data = {"event":{"id":271006, "long_name":"AAU Christmas Bash fixture", "city":"St. Louis", "state":"MO", "locations":[{"location_name":"Bud Dome"}], "schedule_published":True, "days":[DAY1,DAY2]}, "divisions":DIVISIONS}
    elif op == "Courts":
        data = {"courts":COURTS}
    elif op == "RangeMatches":
        v = json["variables"]
        assert v["divisionId"] is None
        after = int(datetime.fromisoformat(v["after"].replace("Z","+00:00")).timestamp())
        before = int(datetime.fromisoformat(v["before"].replace("Z","+00:00")).timestamp())
        assert before - after == 8 * 3600
        # Include both bounds to deliberately exercise duplicate removal.
        data = {"dayRangeMatches":{"items":[m for m in MATCHES if m.get("secs_start") is None or after <= m["secs_start"] <= before], "filter_info":{"is_filtered":False}}}
    else:
        raise AssertionError(op)
    return response({"data":data})

def fake_aes_get(url, **kwargs):
    division = {"DivisionId":230397, "Name":"13 Club", "TeamCount":9, "ColorHex":"#DF5F9F"}
    if url.endswith(f"/{AES_KEY}"):
        data = {"Name":"AES regression fixture","StartDate":DAY1+"T00:00:00","EndDate":DAY1+"T23:59:59","Location":"Epic Training Center","Divisions":[division]}
    elif url.endswith(f"/{AES_KEY}/courts/{DAY1}/300"):
        start = int(datetime(2026, 12, 19, 8, tzinfo=ZoneInfo("America/New_York")).timestamp()*1000)
        data = {"CourtSchedules":[{"Name":"Court 1","CourtMatches":[{"MatchId":1,"Division":division,"CompleteShortName":"R1AM1","ScheduledStartDateTime":start,"ScheduledEndDateTime":start+3599999}]}]}
    else:
        raise AssertionError(url)
    return response(data)

def button(app, label):
    return next(btn for btn in app.button if btn.label == label)

def verify_no_errors(app):
    assert not app.exception, [e.message for e in app.exception]
    assert not app.error, [e.value for e in app.error]

def check_workbooks(app, expected_days):
    result = app.session_state["generated_workbooks"]
    assert result
    for key in ("worksheet_bytes","assignment_bytes"):
        book = load_workbook(BytesIO(result[key]))
        assert len(book.sheetnames) == expected_days, book.sheetnames
        print(key, "sheet names", book.sheetnames)

def main():
    assert extract_otto_event_key(KEY) == KEY
    assert extract_otto_event_key(f"https://events.ottoevent.ai/event/{KEY}/court-grid/0/1/08:00/16:00") == KEY
    assert extract_otto_event_key(f"https://events.sportwrench.com/#/events/{KEY}") == KEY
    assert extract_otto_event_key(f"https://eventslegacy.ottoevent.ai/#/events/{KEY}") == KEY
    with patch("requests.post", side_effect=fake_otto_post):
        info = get_otto_event_info(KEY)
        data = get_otto_match_info(KEY, date.fromisoformat(DAY1), info, "America/New_York")
        all_matches = [m for c in data["CourtSchedules"] for m in c["CourtMatches"]]
        assert len(all_matches) == 2
        first = min(all_matches, key=lambda m:m["ScheduledStartDateTime"])
        assert datetime.fromtimestamp(first["ScheduledStartDateTime"]/1000, ZoneInfo("America/New_York")).strftime("%H:%M") == "08:00"
        assert first["ScheduledEndDateTime"]-first["ScheduledStartDateTime"] == 3599999
        assert first["Division"]["Name"] == "15U"
        assert get_otto_match_info(KEY,date(2026,12,21),info,"America/New_York")["CourtSchedules"] == []

    with patch("requests.post", side_effect=fake_otto_post), patch("requests.get", side_effect=fake_aes_get):
        app = AppTest.from_file(str(HERE / "app.py"), default_timeout=30).run()
        verify_no_errors(app)
        assert app.radio[0].value == "AES"
        app.radio[0].set_value(OTTO).run()
        verify_no_errors(app)
        assert "OTTO EVENT" in app.text_area[0].label
        app.text_area[0].set_value(f"https://events.ottoevent.ai/event/{KEY}\nhttps://events.sportwrench.com/#/events/{KEY}")
        app = button(app,"Fetch Event(s)").click().run()
        verify_no_errors(app)
        assert app.session_state["event_keys"] == [KEY]
        assert app.session_state["event_match_counts"]["total"] == 4
        assert [row["count"] for row in app.session_state["event_match_counts"]["by_day"]] == [2,2]
        assert app.session_state["event_info"]["Location"] == "Bud Dome"
        print("OTTO successfully fetched both days with 4 fixture matches, deduplicated linked event")
        app = button(app,"Generate").click().run()
        verify_no_errors(app)
        check_workbooks(app,2)
        app.radio[0].set_value("AES").run()
        verify_no_errors(app)
        assert not app.session_state["event_info"]
        assert not app.session_state["generated_workbooks"]
        assert not app.text_area[0].value
        app.text_area[0].set_value(AES_KEY)
        app = button(app,"Fetch Event(s)").click().run()
        verify_no_errors(app)
        assert app.session_state["event_match_counts"]["total"] == 1
        app = button(app,"Generate").click().run()
        verify_no_errors(app)
        check_workbooks(app,1)
        print("PASS: OTTO + AES, selector and reset, multi-day count, time conversion, both workbook outputs")
if __name__ == "__main__":
    main()
