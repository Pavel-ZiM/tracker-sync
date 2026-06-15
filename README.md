# TrackerSync

Google Apps Script that syncs campaign data from adset.pro tracker to Google Sheets.

## What It Does

- Fetches campaign stats (clicks, installs, registrations, deposits) via tracker API
- Distributes data across individual buyer sheets (15+ team members)
- Handles timezone offsets (each buyer has their own GTM shift)
- Runs on a timer — zero manual work

## Key Decisions

- Batch requests per buyer to stay within Apps Script 6-min execution limit
- Intermediate caching via Properties Service
- GTM offset column filled by buyers, script recalculates dates on import

## Results

- Daily report preparation: 2.5 hours → 0 (automated)
- Data mismatches: 10-15/week → 0

## Stack

Google Apps Script | adset.pro API | Google Sheets
