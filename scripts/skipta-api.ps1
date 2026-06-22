#requires -Version 5.1
<#
.SYNOPSIS
  Skipta backend API helpers. Reads credentials from .cursor/secrets.local.md
  so secrets never appear on the command line.

.EXAMPLE
  . .\scripts\skipta-api.ps1
  $token = Get-SkiptaToken -Env preprod
  Get-SkiptaDiscovery -Env preprod | ConvertTo-Json -Depth 6
  Get-SkiptaDiscovery -Env preprod -OutFile .\runs\latest\discovery.json
#>

$ErrorActionPreference = 'Stop'

function script:Get-SkiptaSecrets {
    $repoRoot = Split-Path -Parent $PSScriptRoot
    $path = Join-Path $repoRoot '.cursor\secrets.local.md'
    if (-not (Test-Path $path)) { throw "secrets.local.md not found at $path" }
    $content = Get-Content $path -Raw
    $secrets = @{}
    foreach ($line in $content -split "`r?`n") {
        if ($line -match '^\s*-\s*`([A-Z_]+)`\s*=\s*`(.+?)`\s*$') {
            $secrets[$Matches[1]] = $Matches[2]
        }
    }
    return $secrets
}

function script:Resolve-SkiptaDomain {
    param([string]$Env, [string]$Community = 'doctorunite')
    switch ($Env) {
        'prod'     { return "https://$Community.com" }
        'sandbox'  { return "https://$Community-sbox.skipta.com" }
        'demo'     { return "https://$Community-demo.skipta.com" }
        'demo-dev' { return "https://$Community-demo-dev.skipta.com" }
        default    { return "https://$Community-$Env.skipta.com" }
    }
}

function Get-SkiptaToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('dev','qa','uat','preprod','prod','demo','demo-dev','sandbox')][string]$Env,
        [string]$Community = 'doctorunite'
    )
    $s = Get-SkiptaSecrets
    $domain = Resolve-SkiptaDomain -Env $Env -Community $Community
    $body = "client_id=$([uri]::EscapeDataString($s.OAUTH_CLIENT_ID))&client_secret=$([uri]::EscapeDataString($s.OAUTH_CLIENT_SECRET))&grant_type=client_credentials&scope=user_role"
    $resp = Invoke-RestMethod -Uri "$domain/oauth/token" -Method POST -Body $body -ContentType 'application/x-www-form-urlencoded' -TimeoutSec 30
    return $resp.access_token
}

function Get-SkiptaDiscovery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('dev','qa','uat','preprod','prod','demo','demo-dev','sandbox')][string]$Env,
        [string]$Community = 'doctorunite',
        [string]$Skuid,
        [string]$OutFile
    )
    $s = Get-SkiptaSecrets
    if (-not $Skuid) { $Skuid = $s.DEFAULT_TEST_SKUID }
    $token = Get-SkiptaToken -Env $Env -Community $Community
    $domain = Resolve-SkiptaDomain -Env $Env -Community $Community
    $resp = Invoke-RestMethod -Uri "$domain/api/skipta/get/content/url?skuid=$Skuid" -Headers @{ Authorization = "Bearer $token"; Accept = 'application/json' } -TimeoutSec 30
    # Workaround for known API bug: MC/DS seedit URLs come back with /node/ but actual path is /seedit_post/
    # See skipta-pages.mdc "Discovery API bug" note.
    if ($resp.data.seedit_post) {
        foreach ($container in 'MC','DS') {
            $bucket = $resp.data.seedit_post.$container
            if ($bucket) {
                foreach ($key in @($bucket.PSObject.Properties.Name)) {
                    $entry = $bucket.$key
                    if ($entry.url -and $entry.url -match '/node/') {
                        $entry.url = $entry.url -replace '/node/', '/seedit_post/'
                    }
                    if ($entry.passthrough -and $entry.passthrough -match '/node/') {
                        $entry.passthrough = $entry.passthrough -replace '/node/', '/seedit_post/'
                    }
                }
            }
        }
    }
    if ($OutFile) {
        $resp | ConvertTo-Json -Depth 8 | Out-File -FilePath $OutFile -Encoding utf8
    }
    return $resp
}

function Get-SkiptaIdSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('dev','qa','uat','preprod','prod','demo','demo-dev','sandbox')][string]$Env,
        [string]$Community = 'doctorunite',
        [string]$Skuid
    )
    $r = Get-SkiptaDiscovery -Env $Env -Community $Community -Skuid $Skuid
    $d = $r.data
    $first = { param($obj) if ($obj) { ($obj.PSObject.Properties.Name | Select-Object -First 1) } else { $null } }
    [pscustomobject]@{
        Env             = $Env
        Community       = $Community
        Skuid           = if ($Skuid) { $Skuid } else { (Get-SkiptaSecrets).DEFAULT_TEST_SKUID }
        FetchedAt       = (Get-Date).ToString('s')
        career          = & $first $d.career
        career_partner  = & $first $d.career_partners
        disease_spotlight = & $first $d.disease_spotlight
        game            = & $first $d.game
        showcase_iframe = & $first $d.showcase.'IFrame Mode'
        showcase_native = & $first $d.showcase.'Native Mode'
        showcase_custom = & $first $d.showcase.'Custom Mode'
        showcase_video  = & $first $d.showcase.'Video Showcase'
        news            = & $first $d.healthday
        microcommunity  = & $first $d.micro_community
        post_mc         = & $first $d.post.MC
        post_ds         = & $first $d.post.DS
        post_pc         = & $first $d.post.'Non MC/DS'
        seedit_mc       = & $first $d.seedit_post.MC
        seedit_ds       = & $first $d.seedit_post.DS
        seedit_pc       = & $first $d.seedit_post.'Non MC/DS'
    }
}

function Remove-SkiptaUserByEmail {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][ValidateSet('dev','qa','uat','preprod','prod','demo','demo-dev','sandbox')][string]$Env,
        [Parameter(Mandatory)][string]$Email,
        [string]$Community = 'doctorunite'
    )
    if (-not $PSCmdlet.ShouldProcess("$Email on $Env/$Community", 'delete user')) { return }
    $token = Get-SkiptaToken -Env $Env -Community $Community
    $domain = Resolve-SkiptaDomain -Env $Env -Community $Community
    $resp = Invoke-RestMethod -Uri "$domain/api/skipta/user/delete-by-email" -Method POST -Headers @{ Authorization = "Bearer $token"; 'Content-Type' = 'application/json' } -Body (@{ email = $Email } | ConvertTo-Json) -TimeoutSec 30
    return $resp
}

Write-Host "Skipta API helpers loaded. Functions: Get-SkiptaToken, Get-SkiptaDiscovery, Get-SkiptaIdSummary, Remove-SkiptaUserByEmail" -ForegroundColor Green
