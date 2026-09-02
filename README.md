# Python Scheduler

Automates eTimeOffice attendance report downloads and saves parsed attendance data to Supabase.

## What it does

- Downloads the daily attendance report.
- Downloads the current monthly report.
- Downloads the previous three monthly reports at the configured run hour.
- Saves attendance to `emp_attendance`, `emp_monthly`, and `emp_last6months`.

## Check-in adjustment

Immediately before each Supabase insert or upsert, the stored `checkin` value is reduced by seven minutes. Missing values (`00:00:00`) remain unchanged, invalid values are preserved, and times within seven minutes of midnight are safely clamped to `00:00:00` instead of wrapping to the previous day. Checkout and punch values are not changed.

## Required environment variables

- `CORP_ID`
- `ETIME_USERNAME`
- `ETIME_PASSWORD`
- `SUPABASE_URL`
- `SUPABASE_SERVICE_ROLE_KEY`

Optional variables:

- `RUN_HOUR` defaults to `18` in Asia/Kolkata.
- `TEST_MODE=true` bypasses the configured history-run hour.

Store credentials only in GitHub Actions secrets or another secure secret manager. Never commit them to the repository.

## Install and run

```bash
pip install -r requirements.txt
playwright install chromium
python main.py
```

The GitHub Actions workflow in `.github/workflows/run.yml` can run the scheduler using repository secrets.
