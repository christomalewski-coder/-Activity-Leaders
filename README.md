# IKIO Office Sales League Dashboard v2

This is the gamified office TV dashboard.

## What it includes
- Company goal progress
- Individual annual targets
- Weighted forecast
- Closed/won revenue
- Active pipeline
- Weekly meetings
- Weekly quotes
- Gamified leaderboard score
- Top weighted opportunities
- Sales ticker for the office screen

## Data files
Update these files in GitHub:

- `public/master-pipeline.xlsx` - your master pipeline workbook
- `public/sales-goals.json` - annual goals, stretch targets, and weekly KPI goals
- `public/activity-kpis.json` - weekly activity scoreboard for meetings, quotes, calls, wins
- `public/board-adds.json` - whiteboard deals and special additions

## Deploy on Vercel
1. Create a new GitHub repo.
2. Upload all files inside this folder.
3. Import repo into Vercel.
4. Framework: Vite
5. Build command: `npm run build`
6. Output directory: `dist`
7. Deploy.

## Recommended next improvement
Use Google Sheets, Microsoft SharePoint, or Airtable as the live data source so the office dashboard updates without replacing files in GitHub.
