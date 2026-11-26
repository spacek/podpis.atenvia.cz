#!/usr/bin/env pwsh
#Requires -Modules ExchangeOnlineManagement
<#
.SYNOPSIS
    Nastaví schránce v Microsoft 365 (Exchange Online) HTML podpis z generátoru.
.DESCRIPTION
    HTML se bere ze schránky (tlačítko „Kopírovat HTML“ na produkční adrese generátoru) nebo ze souboru.
    Platí pro Outlook na webu, nový Outlook a (s roaming signatures) klasický Outlook pro Windows.
    Mobilní Outlook a Apple Mail mají vlastní podpisy, tam se nepropíše.
.EXAMPLE
    ./Set-Signature.ps1 prusova@atenvia.cz
.EXAMPLE
    ./Set-Signature.ps1 vandrovec@define.cz -HtmlPath vandrovec.html
#>
param(
    [Parameter(Mandatory, Position = 0)][string]$Mailbox,
    [string]$HtmlPath,                      # výchozí: schránka
    [string]$SignatureName = 'Atenvia',
    [switch]$SkipEmailCheck                 # když se přihlašovací adresa liší od e-mailu v podpisu
)
$ErrorActionPreference = 'Stop'

$html = if ($HtmlPath) { Get-Content -Raw $HtmlPath } else { Get-Clipboard -Raw }
if ($html -notmatch '^\s*<table[\s\S]*</table>\s*$') { throw 'Vstup není HTML podpisu – v generátoru použij „Kopírovat HTML“.' }
# Adresy obrázků jsou v podpisu natvrdo podle toho, odkud se generátor otevřel.
if ($html -match 'localhost|127\.0\.0\.1|file://') { throw 'Podpis odkazuje na lokální obrázky – vygeneruj ho z produkční adresy.' }
if (-not $SkipEmailCheck -and $html -notmatch [regex]::Escape("mailto:$Mailbox")) { throw "Podpis není pro $Mailbox (jiný e-mail v podpisu). Přepiš přes -SkipEmailCheck." }

if (-not (Get-ConnectionInformation)) { Connect-ExchangeOnline -ShowBanner:$false }
$null = Get-EXOMailbox -Identity $Mailbox   # spadne srozumitelně, když jsi přihlášený do jiného tenantu

if ((Get-OrganizationConfig).PostponeRoamingSignaturesUntilLater) {
    # Roaming signatures vypnuté: klasické parametry.
    Set-MailboxMessageConfiguration -Identity $Mailbox -SignatureHtml $html -AutoAddSignature $true -AutoAddSignatureOnReply $true
} else {
    # ponytail: roaming signatures zapnuté (výchozí stav tenantu) – tyhle parametry Microsoft nemá zdokumentované.
    # Kdyby přestaly fungovat: Set-OrganizationConfig -PostponeRoamingSignaturesUntilLater $true a pustit znovu.
    Set-MailboxMessageConfiguration -Identity $Mailbox -SignatureName $SignatureName -SignatureHtmlBody $html `
        -DefaultSignature $SignatureName -DefaultSignatureOnReply $SignatureName
}

Get-MailboxMessageConfiguration -Identity $Mailbox |
    Format-List SignatureName, DefaultSignature, DefaultSignatureOnReply, AutoAddSignature, AutoAddSignatureOnReply
