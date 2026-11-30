#Requires -Version 5.1
<#
.SYNOPSIS
    Creates the security groups listed in config\access_mapping.json in your Entra ID tenant.
    Safe to re-run: existing groups are skipped. Use -WhatIf to preview.
.EXAMPLE
    .\New-LabGroups.ps1 -TenantId <your-tenant-id> -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,
    [string]$MappingPath = 'config\access_mapping.json'
)
$ErrorActionPreference = 'Stop'
# Default paths are relative to the repo root (the folder above \scripts)
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path | Split-Path -Parent
function Resolve-RepoPath([string]$Path) { if ([IO.Path]::IsPathRooted($Path)) { $Path } else { Join-Path $RepoRoot $Path } }
foreach ($v in @('HrCsvPath', 'MappingPath', 'SimulatedDirectoryPath', 'LogFolder')) {
    if ((Get-Variable -Name $v -Scope 0 -ErrorAction SilentlyContinue) -and -not $PSBoundParameters.ContainsKey($v)) { Set-Variable -Name $v -Value (Resolve-RepoPath (Get-Variable -Name $v -Scope 0 -ValueOnly)) -WhatIf:$false }
}

$mapping = Get-Content -Raw -Path $MappingPath | ConvertFrom-Json
$names = @(@($mapping.baselineGroups) + @($mapping.departmentGroups.PSObject.Properties | ForEach-Object { $_.Value }) | Select-Object -Unique)

Import-Module Microsoft.Graph.Groups
Connect-MgGraph -TenantId $TenantId -Scopes 'Group.ReadWrite.All' -NoWelcome
$ctx = Get-MgContext
Write-Host "Connected to tenant $($ctx.TenantId) as $($ctx.Account)" -ForegroundColor White

foreach ($name in $names) {
    $safe = $name -replace "'", "''"
    if (Get-MgGroup -Filter "displayName eq '$safe'" -All -ErrorAction Stop) { Write-Host "exists   $name" -ForegroundColor DarkGray; continue }
    if ($PSCmdlet.ShouldProcess($name, 'Create security group')) {
        New-MgGroup -BodyParameter @{
            displayName     = $name
            mailEnabled     = $false
            mailNickname    = ($name -replace '[^A-Za-z0-9]', '')
            securityEnabled = $true
            description     = 'Access group managed by JML automation (IAM lab)'
        } | Out-Null
        Write-Host "created  $name" -ForegroundColor Green
    }
}
