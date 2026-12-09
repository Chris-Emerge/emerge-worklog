"""Anonymized test month. Same times and miles as a real month (so the totals
are realistic) but every name, school, place and activity is a placeholder."""

HOME = "home_location"
LOC = {f"school{i}": f"school{i}_location" for i in range(1, 6)}

SETTINGS = {
    "company": "Emerge Consulting Group",
    "rate": 0.76,
    "home_location": HOME,
    "schools": [{"name": s, "location": loc} for s, loc in LOC.items()],
    "extra_locations": [],
    "distances": [
        {"a": HOME, "b": LOC["school1"], "miles": 6},
        {"a": HOME, "b": LOC["school2"], "miles": 127},
        {"a": HOME, "b": LOC["school3"], "miles": 2},
        {"a": HOME, "b": LOC["school4"], "miles": 4},
        {"a": HOME, "b": LOC["school5"], "miles": 112},
        {"a": LOC["school3"], "b": LOC["school4"], "miles": 4},
    ],
    "employees": [{"id": "employee", "first": "employee_first", "last": "employee_last",
                   "short": "employee_name"}],
    "active_employee": "employee",
    "export_dir": "",
}


def acts(n):
    return ", ".join(f"activity{i}" for i in range(1, n + 1))


def day(date, school, dep, arr, begin, end, ret_arr, miles, n_acts, ret_where=HOME, miles_ret=None):
    return dict(date=date, school=school, dep_time=dep, dep_from=HOME, arr_time=arr, miles_out=miles,
                begin=begin, end=end, ret_dep=end, ret_arr=ret_arr, ret_where=ret_where,
                miles_ret=miles if miles_ret is None else miles_ret, activities=acts(n_acts))


MONTH = [
    day("2026-12-01", "school2", "6:30 AM", "9:00 AM", "9:00 AM", "4:15 PM", "7:30 PM", 127, 12),
    day("2026-12-02", "school3", "7:45 AM", "8:00 AM", "9:00 AM", "12:45 PM", "1:45 PM", 2, 12,
        ret_where=LOC["school4"], miles_ret=4),
    "CONTINUE",  # school4 row comes from draft_next() of the school3 row
    day("2026-12-03", "school5", "6:30 AM", "9:15 AM", "9:15 AM", "3:30 PM", "6:00 PM", 112, 8),
    day("2026-12-04", "school4", "8:15 AM", "8:30 AM", "8:45 AM", "5:15 PM", "5:30 PM", 4, 14),
    day("2026-12-08", "school1", "8:15 AM", "8:30 AM", "8:30 AM", "4:00 PM", "4:15 PM", 6, 20),
    day("2026-12-09", "school2", "6:30 AM", "9:00 AM", "9:00 AM", "3:30 PM", "6:00 PM", 127, 14),
]

CONTINUE_REST = dict(activities=acts(7), end="5:00 PM", ret_dep="5:00 PM", ret_arr="5:15 PM",
                     ret_where=HOME, miles_ret=4)
