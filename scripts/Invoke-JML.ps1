#Requires -Version 5.1
<#
.SYNOPSIS
    Joiner-Mover-Leaver (JML) automation for Microsoft Entra ID.

.DESCRIPTION
    Reads an HR export (CSV) and makes the directory match it:
      Joiner : create the account, set attributes, add baseline + department groups
      Mover  : update department / job title, swap group access (least privilege)
      Leaver : disable the account, revoke sign-in sessions, remove managed group access
    It also:
      - fixes access drift (managed groups that don't match the user's department)
      - flags rehires (HR = Active, account disabled) for manual review instead of auto-enabling
      - flags orphan accounts (enabled accounts with no matching HR record)
    Every decision and action is written to a CSV audit log in .\logs.

    -Simulate runs against a local fake directory (data\simulated_directory.json),
    so you can test everything without an Azure tenant.

.EXAMPLE
    .\Invoke-JML.ps1 -Simulate -WhatIf
    Dry run against the fake directory: shows what would change, changes nothing.
.EXAMPLE
    .\Invoke-JML.ps1 -Simulate
    Apply changes to the fake directory.
.EXAMPLE
    .\Invoke-JML.ps1 -Domain yourtenant.onmicrosoft.com -WhatIf
    Dry run against your real Entra ID tenant (needs the Microsoft.Graph module).
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$HrCsvPath = 'data\hr_employees.csv',
    [string]$MappingPath = 'config\access_mapping.json',
    [string]$Domain = 'contoso.onmicrosoft.com',
    [string]$TenantId,
    [switch]$Simulate,
    [string]$SimulatedDirectoryPath = 'data\simulated_directory.json',
    [datetime]$AsOfDate = (Get-Date).Date,
    [string]$LogFolder = 'logs'
)

$ErrorActionPreference = 'Stop'
# Default paths are relative to the repo root (the folder above \scripts)
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path | Split-Path -Parent
function Resolve-RepoPath([string]$Path) { if ([IO.Path]::IsPathRooted($Path)) { $Path } else { Join-Path $RepoRoot $Path } }
foreach ($v in @('HrCsvPath', 'MappingPath', 'SimulatedDirectoryPath', 'LogFolder')) {
    if ((Get-Variable -Name $v -Scope 0 -ErrorAction SilentlyContinue) -and -not $PSBoundParameters.ContainsKey($v)) { Set-Variable -Name $v -Value (Resolve-RepoPath (Get-Variable -Name $v -Scope 0 -ValueOnly)) -WhatIf:$false }
}
$script:Cmdlet       = $PSCmdlet
$script:DryRun       = [bool]$WhatIfPreference
$script:RunId        = Get-Date -Format 'yyyyMMdd-HHmmss'
$script:Mode         = $(if ($Simulate) { 'Simulated' } else { 'EntraID' }) + $(if ($script:DryRun) { '/DryRun' } else { '' })
$script:Log          = New-Object System.Collections.Generic.List[object]
$script:GroupIdCache = @{}
$script:PlannedUpns  = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$script:Rng          = [System.Security.Cryptography.RandomNumberGenerator]::Create()
$script:LastResult   = $null
$Culture             = [System.Globalization.CultureInfo]::InvariantCulture

#region Logging and action wrapper ------------------------------------------------

function Write-JmlLog {
    param([string]$EmployeeId, [string]$Upn, [string]$EventType, [string]$ActionText, [string]$Result, [string]$Detail = '')
    $script:Log.Add([pscustomobject]@{
        Timestamp  = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
        RunId      = $script:RunId
        Mode       = $script:Mode
        EmployeeId = $EmployeeId
        UPN        = $Upn
        Event      = $EventType
        Action     = $ActionText
        Result     = $Result
        Detail     = $Detail
    })
    $color = switch ($Result) { 'Done' { 'Green' } 'WhatIf' { 'Cyan' } 'Review' { 'Yellow' } 'Failed' { 'Red' } default { 'DarkGray' } }
    $line = '{0,-8} {1,-7} {2,-5} {3,-40} {4}' -f $Result, $EventType, $EmployeeId, $Upn, $ActionText
    if ($Detail) { $line += "  [$Detail]" }
    Write-Host $line -ForegroundColor $color
}

# Runs one change. Honours -WhatIf / -Confirm and logs the outcome.
function Invoke-JmlAction {
    param([string]$EmployeeId, [string]$Upn, [string]$EventType, [string]$ActionText, [scriptblock]$Body)
    $script:LastResult = $null
    if ($script:DryRun -or -not $script:Cmdlet.ShouldProcess($Upn, $ActionText)) {
        Write-JmlLog $EmployeeId $Upn $EventType $ActionText 'WhatIf'
        return $false
    }
    try {
        $script:LastResult = & $Body
        Write-JmlLog $EmployeeId $Upn $EventType $ActionText 'Done'
        return $true
    }
    catch {
        Write-JmlLog $EmployeeId $Upn $EventType $ActionText 'Failed' $_.Exception.Message
        return $false
    }
}
#endregion

#region Directory layer (simulated JSON or Microsoft Graph) -----------------------

function ConvertTo-JmlUser {
    param($Raw)
    [pscustomobject]@{
        Id          = $Raw.id
        EmployeeId  = [string]$Raw.employeeId
        Upn         = $Raw.userPrincipalName
        DisplayName = $Raw.displayName
        Department  = $Raw.department
        JobTitle    = $Raw.jobTitle
        Enabled     = [bool]$Raw.accountEnabled
        Groups      = @($Raw.groups | Where-Object { $_ })
        Raw         = $Raw
    }
}

function Get-DirUser {
    param([string]$EmployeeId)
    if ($Simulate) {
        $raw = $script:SimUsers | Where-Object { [string]$_.employeeId -eq $EmployeeId } | Select-Object -First 1
        if ($raw) { return ConvertTo-JmlUser $raw }
        return $null
    }
    $safeId = $EmployeeId -replace "'", "''"
    $u = Get-MgUser -Filter "employeeId eq '$safeId'" -ConsistencyLevel eventual -CountVariable matchCount -All `
            -Property 'id,employeeId,userPrincipalName,displayName,department,jobTitle,accountEnabled' |
         Select-Object -First 1
    if (-not $u) { return $null }
    $groups = @(Get-MgUserMemberOf -UserId $u.Id -All |
        Where-Object { $_.AdditionalProperties['@odata.type'] -eq '#microsoft.graph.group' } |
        ForEach-Object { $_.AdditionalProperties['displayName'] })
    [pscustomobject]@{
        Id = $u.Id; EmployeeId = $u.EmployeeId; Upn = $u.UserPrincipalName; DisplayName = $u.DisplayName
        Department = $u.Department; JobTitle = $u.JobTitle; Enabled = [bool]$u.AccountEnabled; Groups = $groups; Raw = $null
    }
}

function Get-AllDirUsers {
    if ($Simulate) { return @($script:SimUsers | ForEach-Object { ConvertTo-JmlUser $_ }) }
    @(Get-MgUser -All -Property 'id,employeeId,userPrincipalName,accountEnabled' |
        Where-Object { $_.EmployeeId } |
        ForEach-Object { [pscustomobject]@{ Id = $_.Id; EmployeeId = $_.EmployeeId; Upn = $_.UserPrincipalName; Enabled = [bool]$_.AccountEnabled } })
}

function Test-UpnExists {
    param([string]$Upn)
    if ($Simulate) { return [bool]($script:SimUsers | Where-Object { $_.userPrincipalName -eq $Upn }) }
    $safe = $Upn -replace "'", "''"
    [bool](Get-MgUser -Filter "userPrincipalName eq '$safe'" -All)
}

function Get-UniqueUpn {
    param([string]$First, [string]$Last)
    $base = ("$First.$Last").ToLowerInvariant() -replace '[^a-z0-9.]', ''
    $candidate = "$base@$Domain"
    $n = 2
    while ((Test-UpnExists $candidate) -or $script:PlannedUpns.Contains($candidate)) {
        $candidate = "$base$n@$Domain"; $n++
    }
    [void]$script:PlannedUpns.Add($candidate)
    $candidate
}

function Get-GroupId {
    param([string]$Name)
    if (-not $script:GroupIdCache.ContainsKey($Name)) {
        $safe = $Name -replace "'", "''"
        $g = @(Get-MgGroup -Filter "displayName eq '$safe'" -All)
        if ($g.Count -ne 1) { throw "Expected exactly one group named '$Name', found $($g.Count). Run New-LabGroups.ps1 first." }
        $script:GroupIdCache[$Name] = $g[0].Id
    }
    $script:GroupIdCache[$Name]
}

function Get-SecureIndex {
    param([int]$Max)
    $bytes = New-Object byte[] 4
    $script:Rng.GetBytes($bytes)
    [int]([BitConverter]::ToUInt32($bytes, 0) % [uint32]$Max)
}

function New-TempPassword {
    $sets = @('ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnpqrstuvwxyz', '23456789', '!@#%*-_+?')
    $all = -join $sets
    $chars = New-Object System.Collections.Generic.List[char]
    foreach ($s in $sets) { $chars.Add($s[(Get-SecureIndex $s.Length)]) }
    while ($chars.Count -lt 16) { $chars.Add($all[(Get-SecureIndex $all.Length)]) }
    -join ($chars | Sort-Object { Get-SecureIndex 1000000 })
}

function New-DirUser {
    param($Row, [string]$NewUpn, [string]$Password)
    $displayName = "$($Row.FirstName) $($Row.LastName)"
    if ($Simulate) {
        $raw = [pscustomobject]@{
            id = "sim-$($Row.EmployeeId)"; employeeId = [string]$Row.EmployeeId; userPrincipalName = $NewUpn
            displayName = $displayName; department = $Row.Department; jobTitle = $Row.JobTitle
            accountEnabled = $true; groups = @()
        }
        [void]$script:SimUsers.Add($raw)
        return ConvertTo-JmlUser $raw
    }
    $u = New-MgUser -BodyParameter @{
        accountEnabled    = $true
        displayName       = $displayName
        givenName         = $Row.FirstName
        surname           = $Row.LastName
        mailNickname      = ($NewUpn -split '@')[0]
        userPrincipalName = $NewUpn
        employeeId        = [string]$Row.EmployeeId
        department        = $Row.Department
        jobTitle          = $Row.JobTitle
        passwordProfile   = @{ password = $Password; forceChangePasswordNextSignIn = $true }
    }
    [pscustomobject]@{
        Id = $u.Id; EmployeeId = [string]$Row.EmployeeId; Upn = $NewUpn; DisplayName = $displayName
        Department = $Row.Department; JobTitle = $Row.JobTitle; Enabled = $true; Groups = @(); Raw = $null
    }
}

function Set-DirUserJob {
    param($User, [string]$Department, [string]$JobTitle)
    if ($Simulate) { $User.Raw.department = $Department; $User.Raw.jobTitle = $JobTitle; return }
    Update-MgUser -UserId $User.Id -BodyParameter @{ department = $Department; jobTitle = $JobTitle }
}

function Add-DirGroupMember {
    param($User, [string]$Group)
    if ($Simulate) { $User.Raw.groups = @(@($User.Raw.groups) + $Group); return }
    New-MgGroupMember -GroupId (Get-GroupId $Group) -DirectoryObjectId $User.Id
}

function Remove-DirGroupMember {
    param($User, [string]$Group)
    if ($Simulate) { $User.Raw.groups = @($User.Raw.groups | Where-Object { $_ -ne $Group }); return }
    Remove-MgGroupMemberByRef -GroupId (Get-GroupId $Group) -DirectoryObjectId $User.Id
}

function Disable-DirUser {
    param($User)
    if ($Simulate) { $User.Raw.accountEnabled = $false; return }
    Update-MgUser -UserId $User.Id -BodyParameter @{ accountEnabled = $false }
}

function Revoke-DirUserSessions {
    param($User)
    if ($Simulate) { return }   # nothing to revoke in the fake directory
    $null = Revoke-MgUserSignInSession -UserId $User.Id
}
#endregion

function ConvertTo-HrDate {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    [datetime]::ParseExact($Value.Trim(), 'yyyy-MM-dd', $Culture)
}

#region Load inputs ---------------------------------------------------------------

$hrRows = @(Import-Csv -Path $HrCsvPath)
$required = 'EmployeeId', 'FirstName', 'LastName', 'Department', 'JobTitle', 'StartDate', 'EndDate', 'Status'
$missing = @($required | Where-Object { $hrRows.Count -gt 0 -and $hrRows[0].PSObject.Properties.Name -notcontains $_ })
if ($missing.Count) { throw "HR file is missing column(s): $($missing -join ', ')" }

$mapping  = Get-Content -Raw -Path $MappingPath | ConvertFrom-Json
$baseline = @($mapping.baselineGroups)
$deptMap  = @{}
foreach ($p in $mapping.departmentGroups.PSObject.Properties) { $deptMap[$p.Name] = @($p.Value) }
$managed = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
foreach ($g in $baseline) { [void]$managed.Add($g) }
foreach ($list in $deptMap.Values) { foreach ($g in $list) { [void]$managed.Add($g) } }

if ($Simulate) {
    if (-not (Test-Path $SimulatedDirectoryPath)) {
        $seed = [IO.Path]::ChangeExtension($SimulatedDirectoryPath, '.seed.json')
        Copy-Item -Path $seed -Destination $SimulatedDirectoryPath -WhatIf:$false
    }
    $simDoc = Get-Content -Raw -Path $SimulatedDirectoryPath | ConvertFrom-Json
    $script:SimUsers = New-Object System.Collections.ArrayList
    foreach ($u in @($simDoc.users)) { [void]$script:SimUsers.Add($u) }
}
else {
    foreach ($m in 'Microsoft.Graph.Users', 'Microsoft.Graph.Groups', 'Microsoft.Graph.Users.Actions') {
        if (-not (Get-Module -ListAvailable -Name $m)) { throw "Module $m not found. Run: Install-Module Microsoft.Graph -Scope CurrentUser" }
        Import-Module $m
    }
    if (-not $TenantId) { throw 'Pass -TenantId <your tenant ID> (Entra admin center > Overview) so you sign in to the right tenant.' }
    Connect-MgGraph -TenantId $TenantId -Scopes 'User.ReadWrite.All', 'Group.ReadWrite.All' -NoWelcome
    $ctx = Get-MgContext
    Write-Host "Connected to tenant $($ctx.TenantId) as $($ctx.Account)" -ForegroundColor White
}
#endregion

#region Process HR records --------------------------------------------------------

Write-Host ''
Write-Host "JML run $($script:RunId) | mode: $($script:Mode) | as of $($AsOfDate.ToString('yyyy-MM-dd')) | $($hrRows.Count) HR records" -ForegroundColor White
Write-Host ('-' * 100) -ForegroundColor DarkGray

$hrIds = New-Object 'System.Collections.Generic.HashSet[string]'

foreach ($row in $hrRows) {
    $id = ([string]$row.EmployeeId).Trim()
    if (-not $id) { Write-JmlLog '' '' 'Input' 'Row has no EmployeeId' 'Review'; continue }
    [void]$hrIds.Add($id)

    try {
        $start = ConvertTo-HrDate $row.StartDate
        $end   = ConvertTo-HrDate $row.EndDate
    }
    catch { Write-JmlLog $id '' 'Input' 'Invalid StartDate/EndDate (expected yyyy-MM-dd)' 'Review'; continue }

    $user = Get-DirUser $id
    $userUpn = $(if ($user) { $user.Upn } else { '' })
    $isLeaver = ($row.Status -eq 'Terminated') -or ($end -and $end -lt $AsOfDate)

    # ---- LEAVER: cut access fast, keep the account (disabled) for audit/retention
    if ($isLeaver) {
        if (-not $user) { Write-JmlLog $id '' 'Leaver' 'No account found' 'Skipped'; continue }
        $held = @($user.Groups | Where-Object { $managed.Contains($_) })
        if (-not $user.Enabled -and $held.Count -eq 0) { Write-JmlLog $id $userUpn 'Leaver' 'Already offboarded' 'Skipped'; continue }
        if ($user.Enabled) {
            [void](Invoke-JmlAction $id $userUpn 'Leaver' 'Disable account' { Disable-DirUser $user })
            [void](Invoke-JmlAction $id $userUpn 'Leaver' 'Revoke all sign-in sessions' { Revoke-DirUserSessions $user })
        }
        foreach ($g in $held) { [void](Invoke-JmlAction $id $userUpn 'Leaver' "Remove from $g" { Remove-DirGroupMember $user $g }) }
        continue
    }

    if (-not $deptMap.ContainsKey([string]$row.Department)) {
        Write-JmlLog $id $userUpn 'Input' "Department '$($row.Department)' has no access mapping" 'Review' 'add it to access_mapping.json'
        continue
    }
    $target = @(@($baseline) + @($deptMap[[string]$row.Department]) | Select-Object -Unique)

    # ---- JOINER
    if (-not $user) {
        if ($start -and $start -gt $AsOfDate) {
            Write-JmlLog $id '' 'Joiner' "Starts $($start.ToString('yyyy-MM-dd')), not created yet" 'Skipped'
            continue
        }
        $newUpn = Get-UniqueUpn $row.FirstName $row.LastName
        $tempPassword = New-TempPassword
        $created = Invoke-JmlAction $id $newUpn 'Joiner' "Create account ($($row.Department) / $($row.JobTitle))" {
            New-DirUser -Row $row -NewUpn $newUpn -Password $tempPassword
        }
        if ($created) { $user = $script:LastResult }
        elseif (-not $script:DryRun) { continue }   # creation failed; don't try to add groups
        foreach ($g in $target) { [void](Invoke-JmlAction $id $newUpn 'Joiner' "Add to $g" { Add-DirGroupMember $user $g }) }
        if ($created -and -not $Simulate) {
            Write-Host "         Temporary password for $newUpn (shown once, not logged): $tempPassword" -ForegroundColor Magenta
        }
        continue
    }

    # ---- REHIRE: never auto-enable a disabled account
    if (-not $user.Enabled) {
        Write-JmlLog $id $userUpn 'Rehire' 'HR says Active but account is disabled' 'Review' 're-enable only with manager/HR approval'
        continue
    }

    # ---- MOVER / ACCESS DRIFT
    $deptChanged  = $user.Department -ne $row.Department
    $titleChanged = $user.JobTitle -ne $row.JobTitle
    if ($deptChanged -or $titleChanged) {
        $text = "Update job '$($user.Department) / $($user.JobTitle)' -> '$($row.Department) / $($row.JobTitle)'"
        [void](Invoke-JmlAction $id $userUpn 'Mover' $text { Set-DirUserJob $user $row.Department $row.JobTitle })
    }
    $groupEvent = $(if ($deptChanged) { 'Mover' } else { 'Drift' })
    $toRemove = @($user.Groups | Where-Object { $managed.Contains($_) -and ($target -notcontains $_) })
    $toAdd    = @($target | Where-Object { $user.Groups -notcontains $_ })
    foreach ($g in $toRemove) { [void](Invoke-JmlAction $id $userUpn $groupEvent "Remove from $g" { Remove-DirGroupMember $user $g }) }
    foreach ($g in $toAdd)    { [void](Invoke-JmlAction $id $userUpn $groupEvent "Add to $g" { Add-DirGroupMember $user $g }) }
    if (-not ($deptChanged -or $titleChanged) -and $toRemove.Count -eq 0 -and $toAdd.Count -eq 0) {
        Write-JmlLog $id $userUpn 'Active' 'No change needed' 'Skipped'
    }
}

# ---- ORPHANS: enabled accounts with no HR record
foreach ($u in (Get-AllDirUsers)) {
    if ($u.EmployeeId -and $u.Enabled -and -not $hrIds.Contains([string]$u.EmployeeId)) {
        Write-JmlLog $u.EmployeeId $u.Upn 'Orphan' 'Enabled account has no HR record' 'Review' 'confirm with HR, then offboard'
    }
}
#endregion

#region Save and report -----------------------------------------------------------

if ($Simulate -and -not $script:DryRun) {
    $simDoc.users = @($script:SimUsers)
    ConvertTo-Json -InputObject $simDoc -Depth 6 | Set-Content -Path $SimulatedDirectoryPath -Encoding UTF8 -WhatIf:$false
}

New-Item -ItemType Directory -Force -Path $LogFolder -WhatIf:$false | Out-Null
$logFile = Join-Path $LogFolder "jml-$($script:RunId).csv"
$script:Log | Export-Csv -Path $logFile -NoTypeInformation -Encoding UTF8 -WhatIf:$false

Write-Host ('-' * 100) -ForegroundColor DarkGray
Write-Host 'Summary:' -ForegroundColor White
$script:Log | Group-Object Result | Sort-Object Name | ForEach-Object { Write-Host ('  {0,-8} {1}' -f $_.Name, $_.Count) }
Write-Host "Audit log: $logFile"
if ($script:DryRun) { Write-Host 'Dry run: nothing was changed.' -ForegroundColor Cyan }

if (@($script:Log | Where-Object { $_.Result -eq 'Failed' }).Count) { exit 1 }
#endregion
