#------------------------------------------------------
# CONFIGURATION - update these values before running
# Real values can go in scripts/config.local.ps1 (gitignored);
# anything set there overrides the placeholders below.
#------------------------------------------------------
$SiteURL        = "https://yourtenant.sharepoint.com/sites/yoursite"
$ClientId       = "00000000-0000-0000-0000-000000000000"   # your PnP PowerShell app registration
$ListName       = "Requests"
$TriageGroup    = "Request Triage"
$TestRun        = $true    # Set to $false to execute write operations

$LocalConfig = Join-Path $PSScriptRoot "config.local.ps1"
If (Test-Path $LocalConfig) { . $LocalConfig }

#------------------------------------------------------
# CONNECT
#------------------------------------------------------
Import-Module PnP.PowerShell -ErrorAction Stop
Connect-PnPOnline -Url $SiteURL -Interactive -ClientId $ClientId -ErrorAction Stop

#------------------------------------------------------
# MAIN LOGIC
#------------------------------------------------------
Try {
    If ($TestRun) { Write-Host "TEST RUN - no changes will be made." -ForegroundColor Yellow }

    $Web = Get-PnPWeb -ErrorAction Stop
    Write-Host "Connected to: $($Web.Title) ($SiteURL)" -ForegroundColor Gray

    $Existing = Get-PnPList -Identity $ListName -ErrorAction SilentlyContinue
    If ($Existing) { Write-Host "List '$ListName' already exists - missing fields will be added." -ForegroundColor Yellow }

    $Fields = @(
        @{ Name = "RequestDescription"; Display = "Description";      Type = "Note" },
        @{ Name = "Category";           Display = "Category";         Type = "Choice"; Choices = @("Facilities","IT","HR","Other") },
        @{ Name = "Priority";           Display = "Priority";         Type = "Choice"; Choices = @("Low","Normal","High","Urgent") },
        @{ Name = "Status";             Display = "Status";           Type = "Choice"; Choices = @("New","In Review","In Progress","Resolved","Rejected") },
        @{ Name = "DueDate";            Display = "Due Date";         Type = "DateTime" },
        @{ Name = "AssignedTo";         Display = "Assigned To";      Type = "User" },
        @{ Name = "ResolutionNotes";    Display = "Resolution Notes"; Type = "Note" }
    )
    $Indexes = @("Status","Category","AssignedTo","Author")

    If (-not $TestRun) {
        If (-not $Existing) {
            New-PnPList -Title $ListName -Template GenericList -OnQuickLaunch -ErrorAction Stop | Out-Null
            Write-Host "Created list $ListName" -ForegroundColor Green
        }

        ForEach ($F in $Fields) {
            If (Get-PnPField -List $ListName -Identity $F.Name -ErrorAction SilentlyContinue) {
                Write-Host "Field $($F.Name) already exists" -ForegroundColor Gray
                Continue
            }
            If ($F.Choices) {
                Add-PnPField -List $ListName -InternalName $F.Name -DisplayName $F.Display -Type Choice -Choices $F.Choices -AddToDefaultView -ErrorAction Stop | Out-Null
            } Else {
                Add-PnPField -List $ListName -InternalName $F.Name -DisplayName $F.Display -Type $F.Type -AddToDefaultView -ErrorAction Stop | Out-Null
            }
            Write-Host "Added field $($F.Name)" -ForegroundColor Green
        }

        Set-PnPField -List $ListName -Identity "Priority" -Values @{ DefaultValue = "Normal" } -ErrorAction Stop
        Set-PnPField -List $ListName -Identity "Status"   -Values @{ DefaultValue = "New" }    -ErrorAction Stop
        Set-PnPField -List $ListName -Identity "DueDate"  -Values @{ DisplayFormat = 0 }       -ErrorAction Stop  # 0 = DateOnly
        Write-Host "Set defaults and date-only format" -ForegroundColor Green

        ForEach ($Idx in $Indexes) {
            Set-PnPField -List $ListName -Identity $Idx -Values @{ Indexed = $true } -ErrorAction Stop
            Write-Host "Indexed $Idx" -ForegroundColor Green
        }

        If (-not (Get-PnPGroup -Identity $TriageGroup -ErrorAction SilentlyContinue)) {
            New-PnPGroup -Title $TriageGroup -ErrorAction Stop | Out-Null
            Set-PnPGroupPermissions -Identity $TriageGroup -AddRole "Contribute" -ErrorAction Stop
            Write-Host "Created group $TriageGroup (Contribute)" -ForegroundColor Green
        } Else {
            Write-Host "Group $TriageGroup already exists" -ForegroundColor Gray
        }
    } Else {
        If (-not $Existing) { Write-Host "[TEST] Would create list '$ListName'" -ForegroundColor Cyan }
        ForEach ($F in $Fields) { Write-Host "[TEST] Would add field $($F.Name) ($($F.Type))" -ForegroundColor Cyan }
        Write-Host "[TEST] Would set defaults: Priority=Normal, Status=New; DueDate date-only" -ForegroundColor Cyan
        Write-Host "[TEST] Would index: $($Indexes -join ', ')" -ForegroundColor Cyan
        Write-Host "[TEST] Would create group '$TriageGroup' with Contribute" -ForegroundColor Cyan
    }

} Catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
} Finally {
    Disconnect-PnPOnline
}
