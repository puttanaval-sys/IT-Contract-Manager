# Windows Task Scheduler runs this daily.
import urllib.request
urllib.request.urlopen("http://127.0.0.1:5000/send-reminders",timeout=60).read()
print("Reminder job completed.")
