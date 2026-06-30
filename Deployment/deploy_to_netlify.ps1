<#
.SYNOPSIS
    Deploy the FazDane research site to Netlify (production), including the
    site-wide Basic Auth Edge Function.

.DESCRIPTION
    The site is already linked to a Netlify site (see netlify-site/.netlify/state.json).
    This script publishes the netlify-site folder to production.

    Password protection is enforced by netlify-site/netlify/edge-functions/auth.js,
    which reads the SITE_PASSWORD (and optional SITE_USERNAME) environment variable.
    Set that secret ONCE in Netlify before/after the first deploy:

        netlify env:set SITE_PASSWORD "your-password-here"
        # optional, defaults to "research":
        netlify env:set SITE_USERNAME "your-username"

    Do NOT hard-code the password in this script or commit it to the repo.

.NOTES
    Requires the Netlify CLI:  npm install -g netlify-cli
    And an authenticated session:  netlify login
#>

[CmdletBinding()]
param(
    [switch]$Preview  # deploy a draft preview instead of production
)

$ErrorActionPreference = "Stop"

# Repo root is the parent of this script's folder (Deployment\).
$root = Split-Path -Parent $PSScriptRoot
$site = Join-Path $root "netlify-site"

if (-not (Test-Path $site)) {
    Write-Error "Site folder not found: $site"
    exit 1
}

if (-not (Get-Command netlify -ErrorAction SilentlyContinue)) {
    Write-Error "Netlify CLI not found. Install it with:  npm install -g netlify-cli"
    exit 1
}

Write-Host "Publishing site folder: $site" -ForegroundColor Cyan

Push-Location $site
try {
    if ($Preview) {
        Write-Host "Deploying DRAFT preview..." -ForegroundColor Yellow
        netlify deploy --dir="."
    }
    else {
        Write-Host "Deploying to PRODUCTION..." -ForegroundColor Green
        netlify deploy --prod --dir="."
    }
}
finally {
    Pop-Location
}

Write-Host ""
Write-Host "Done. Reminder: ensure SITE_PASSWORD is set in Netlify:" -ForegroundColor Cyan
Write-Host '    netlify env:set SITE_PASSWORD "your-password-here"' -ForegroundColor Gray
