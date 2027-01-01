$ErrorActionPreference = "Continue"
$repoDir = "C:\Users\om prakash\.gemini\antigravity\scratch\employee_audit_app"
Set-Location $repoDir

# Only run between 08:00 AM and 09:45 PM local Nepal Time
$now = Get-Date
if ($now.Hour -lt 8 -or $now.Hour -ge 22) {
    exit 0
}

$todayStr = $now.ToString("dd MMM yyyy", [System.Globalization.CultureInfo]::InvariantCulture)
$env:HEADLESS = "true"
$env:PYTHONUNBUFFERED = "1"

# Sync latest remote first
git pull --rebase -X ours origin main | Out-Null

# Scrape today's live team data
python audit_automation.py --employee "ALL TEAM" --from-date "$todayStr" --to-date "$todayStr" --non-interactive

# Commit and push if anything changed
git add audit_report_ALL_TEAM_*.xlsx EXECUTIVE_TEAM_AUDIT_REPORT_*.xlsx master_audit_history.csv
$diff = git diff --staged --quiet
if ($LASTEXITCODE -ne 0) {
    git commit -m "Auto-refresh (Local): Update latest team audit reports [skip ci]"
    git pull --rebase -X ours origin main
    git push origin main
}
