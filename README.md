# RaceShed Fantasy V25.5 Excel Edition

This version keeps the V25 look but reads RaceShed data from Excel.

## Weekly Update

1. Open `Race_Shed_Fantasy_League.xlsx`.
2. Enter player picks/results like usual.
3. Save the workbook.
4. In GitHub, replace this file:

   `public/Race_Shed_Fantasy_League.xlsx`

5. Commit the change.
6. Vercel redeploys automatically.

## Local Test

```bash
npm install
npm run dev
```

## Vercel Settings

- Framework: Vite
- Install Command: npm install
- Build Command: npm run build
- Output Directory: dist

## Excel Sheets Used

- Players
- Schedule
- WeeklyPicks
- RaceSummary
- Dashboard

The app uses `src/data.js` as backup data if the Excel file is missing or fails to load.
