from datetime import datetime
import calendar

# Mexico UTC-6
# March 23, 2026 00:00:00 CST -> March 23, 2026 06:00:00 UTC
t1 = datetime(2026, 3, 23, 6, 0, 0)
ts1 = int(calendar.timegm(t1.utctimetuple()))

# March 24, 2026 06:00:00 UTC
t2 = datetime(2026, 3, 24, 6, 0, 0)
ts2 = int(calendar.timegm(t2.utctimetuple()))

print(f"TIME_FROM: {ts1}")
print(f"TIME_TO: {ts2}")
