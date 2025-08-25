# PowerShell script to run the outing automation
# This can be scheduled with Windows Task Scheduler

# Change to the script directory
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptDir

# Run the Python script
try {
    python Outing_changes.py
    Write-Host "Automation completed successfully at $(Get-Date)"
} catch {
    Write-Error "Automation failed: $_"
    exit 1
}
