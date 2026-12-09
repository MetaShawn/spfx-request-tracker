#------------------------------------------------------
# CONFIGURATION - update these values before running
# Real values can go in scripts/config.local.ps1 (gitignored);
# anything set there overrides the placeholders below.
#------------------------------------------------------
$TenantURL     = "https://yourtenant.sharepoint.com"
$ClientId      = "00000000-0000-0000-0000-000000000000"   # your PnP PowerShell app registration
$PackagePath   = Join-Path $PSScriptRoot "..\sharepoint\solution\request-tracker.sppkg"
$TestRun       = $true    # Set to $false to upload and publish

$LocalConfig = Join-Path $PSScriptRoot "config.local.ps1"
If (Test-Path $LocalConfig) { . $LocalConfig }

#------------------------------------------------------
# CONNECT
#------------------------------------------------------
Import-Module PnP.PowerShell -ErrorAction Stop
Connect-PnPOnline -Url $TenantURL -Interactive -ClientId $ClientId -ErrorAction Stop

#------------------------------------------------------
# MAIN LOGIC
#------------------------------------------------------
Try {
    If ($TestRun) { Write-Host "TEST RUN - no changes will be made." -ForegroundColor Yellow }

    # Package checks
    If (-not (Test-Path $PackagePath)) { Throw "Package not found: $PackagePath - run 'npm run build' first." }
    $Pkg = Get-Item $PackagePath
    Write-Host ("Package: {0} ({1:N0} KB, built {2})" -f $Pkg.Name, ($Pkg.Length / 1KB), $Pkg.LastWriteTime) -ForegroundColor Gray

    # Find the tenant app catalog
    $CatalogURL = Get-PnPTenantAppCatalogUrl -ErrorAction Stop
    If (-not $CatalogURL) { Throw "No tenant app catalog found. Create one: SharePoint admin center > More features > Apps > Open." }
    Write-Host "App catalog: $CatalogURL" -ForegroundColor Gray

    # Show what's there now
    $Existing = Get-PnPApp -Scope Tenant -ErrorAction SilentlyContinue | Where-Object { $_.Title -like "*request-tracker*" }
    If ($Existing) {
        Write-Host "Currently deployed: $($Existing.Title) v$($Existing.InstalledVersion) (deployed: $($Existing.Deployed))" -ForegroundColor Gray
    } Else {
        Write-Host "Not deployed yet - this will be the first upload." -ForegroundColor Gray
    }

    If (-not $TestRun) {
        $App = Add-PnPApp -Path $PackagePath -Scope Tenant -Publish -SkipFeatureDeployment -Overwrite -ErrorAction Stop
        Write-Host "Uploaded and published: $($App.Title) ($($App.Id))" -ForegroundColor Green
        Write-Host "Available on every site (tenant-wide). Create the app page next." -ForegroundColor Green
    } Else {
        Write-Host "[TEST] Would upload $($Pkg.Name) to $CatalogURL, publish it tenant-wide, overwriting any existing copy" -ForegroundColor Cyan
    }

} Catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
} Finally {
    Disconnect-PnPOnline
}
