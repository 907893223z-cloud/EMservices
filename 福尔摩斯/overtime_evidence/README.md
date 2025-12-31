# Overtime Evidence Collector

Simple Tkinter app to collect 5 categories of overtime evidence, store screenshots by date, and export an RTF report.

## Run

```powershell
python app.py
```

## Defaults
- Root directory: `C:\Users\RichardZuoYueming\Desktop\place holder\evi`
- Reminder time: `19:00`
- Export name: `YYYY-MM-DD_加班记录.rtf`

## Completion rules
- Items 1-4 need at least one screenshot.
- Daily log needs at least 3 non-empty lines.

## Notes
- Screenshots are copied into `YYYY-MM-DD/<category>/`.
- Removing a screenshot only removes it from the record; the file stays on disk.
- Supported image formats in the RTF export: PNG, JPG, JPEG.

## Optional daily reminder (Windows Task Scheduler)
If you want a reminder even when the app is not already running, create a scheduled task:

```powershell
$python = (Get-Command python).Source
$app = "C:\Users\RichardZuoYueming\Desktop\code_lib\福尔摩斯\overtime_evidence\app.py"
schtasks /Create /SC DAILY /TN "OvertimeEvidenceReminder" /TR "\"$python\" \"$app\" --reminder" /ST 19:00 /F
```

Update `/ST 19:00` to your desired time.
