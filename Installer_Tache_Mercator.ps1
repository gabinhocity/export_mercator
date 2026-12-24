<#
.SYNOPSIS
    Installe la sauvegarde Mercator en tâche planifiée sous le compte SYSTEM.
.DESCRIPTION
    À lancer une fois, dans PowerShell ouvert en administrateur, sur le serveur :
      1. réserve le dossier du script à SYSTEM et aux administrateurs ;
      2. demande et chiffre le mot de passe du compte API (lisible par SYSTEM) ;
      3. teste la configuration et la connexion sous le compte SYSTEM ;
      4. crée la tâche planifiée quotidienne si le test réussit.
    Relancer le script pour changer le mot de passe ou l'heure.
.PARAMETER Heure
    Heure de lancement quotidien, au format HH:mm.
.PARAMETER GarderIdentifiants
    Réutilise les identifiants déjà enregistrés.
#>
#Requires -Version 5.1
#Requires -RunAsAdministrator
[CmdletBinding()]
param(
    [ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')][string]$Heure = '02:00',
    [string]$NomTache = 'Sauvegarde Mercator',
    [switch]$GarderIdentifiants
)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$Dossier = $PSScriptRoot.TrimEnd('\')
$Script = Join-Path $Dossier 'Backup_Mercator_Complet.ps1'
$Config = Join-Path $Dossier 'Mercator.config.psd1'
$Identifiants = Join-Path $Dossier 'mercator_cred.dat'
$Journaux = Join-Path $Dossier 'Logs'

function Invoke-Icacls {
    param([string[]]$Arguments)
    $Sortie = & "$env:SystemRoot\System32\icacls.exe" @Arguments
    if ($LASTEXITCODE -ne 0) { throw "icacls a échoué ($LASTEXITCODE) : $($Sortie -join ' ')" }
}
function New-ActionSauvegarde {
    param([string]$Option = '')
    $Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" {1}' -f $Script, $Option
    New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument $Arguments.Trim() -WorkingDirectory $Dossier
}

# --- Contrôles ---
foreach ($Fichier in @($Script, $Config)) {
    if (-not (Test-Path -LiteralPath $Fichier -PathType Leaf)) { throw "Fichier absent : $Fichier" }
}
$Lecteur = New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($Dossier))
if ($Lecteur.DriveType -ne 'Fixed') { throw "Le script doit être sur un disque local, par exemple C:\Mercator\Script." }
if ($Dossier -match '^[A-Za-z]:$' -or $Dossier -like "$env:SystemDrive\Users\*" -or $Dossier -like "$env:SystemRoot*") {
    throw "Placer les fichiers dans un dossier dédié, par exemple C:\Mercator\Script (actuel : $Dossier)."
}
$Parametres = Import-PowerShellDataFile -LiteralPath $Config
if ("$($Parametres.ApiBase) $($Parametres.BackupRoot)" -match 'A_COMPLETER') { throw "Compléter d'abord ApiBase et BackupRoot dans $Config" }
if (("$($Parametres.BackupRoot)".TrimEnd('\') + '\') -like "$Dossier\*") { throw "BackupRoot doit être en dehors du dossier du script ($Dossier)." }

# --- 1. Droits ---
# SYSTEM exécute ce script : un utilisateur capable de le modifier deviendrait administrateur du serveur.
Write-Host "1/4 Droits de $Dossier réservés à SYSTEM et aux administrateurs"
Invoke-Icacls @($Dossier, '/inheritance:r', '/grant:r', '*S-1-5-18:(OI)(CI)F', '*S-1-5-32-544:(OI)(CI)F')
Invoke-Icacls @("$Dossier\*", '/reset', '/T', '/Q')
Invoke-Icacls @($Dossier, '/setowner', '*S-1-5-32-544', '/T', '/Q')
Get-ChildItem -LiteralPath $Dossier -Filter '*.ps*1' -File | Unblock-File

# --- 2. Identifiants ---
if ($GarderIdentifiants -and (Test-Path -LiteralPath $Identifiants)) { Write-Host '2/4 Identifiants existants conservés' }
else {
    Write-Host '2/4 Identifiants du compte API Mercator'
    $Saisie = Get-Credential -Message 'Compte API Mercator (exemple : backup-mercator)'
    if ($null -eq $Saisie) { throw 'Saisie annulée.' }
    Add-Type -AssemblyName System.Security
    $Json = @{ login = $Saisie.UserName.TrimStart('\'); password = $Saisie.GetNetworkCredential().Password } | ConvertTo-Json -Compress
    # Portée machine : SYSTEM peut déchiffrer. La protection vient aussi des droits posés à l'étape 1.
    $Chiffre = [Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($Json), $null, [Security.Cryptography.DataProtectionScope]::LocalMachine)
    [IO.File]::WriteAllText($Identifiants, [Convert]::ToBase64String($Chiffre))
    $Json = $null; $Saisie = $null
}

# --- 3. Test sous SYSTEM ---
Write-Host '3/4 Test sous le compte SYSTEM...'
# Le SID fonctionne quelle que soit la langue de Windows.
$Principal = New-ScheduledTaskPrincipal -UserId 'S-1-5-18' -LogonType ServiceAccount -RunLevel Highest
$NomTest = "$NomTache (test)"
$Debut = Get-Date
$null = Register-ScheduledTask -TaskName $NomTest -Action (New-ActionSauvegarde '-TestOnly') -Principal $Principal -Force
try {
    Start-ScheduledTask -TaskName $NomTest
    $Limite = $Debut.AddSeconds([int]$Parametres.TimeoutSec + 60)
    do {
        Start-Sleep -Seconds 2
        # 267011 = jamais lancée, 267009 = en cours
        $Code = (Get-ScheduledTaskInfo -TaskName $NomTest).LastTaskResult
    } while (@(267009, 267011) -contains $Code -and (Get-Date) -lt $Limite)
}
finally {
    Stop-ScheduledTask -TaskName $NomTest -ErrorAction SilentlyContinue
    Unregister-ScheduledTask -TaskName $NomTest -Confirm:$false
}
$Journal = Get-ChildItem -LiteralPath $Journaux -Filter 'BackupMercator_*.log' -ErrorAction SilentlyContinue |
    Where-Object { $_.LastWriteTime -ge $Debut } | Sort-Object LastWriteTime | Select-Object -Last 1
if ($null -ne $Journal) {
    $Lignes = @(Get-Content -LiteralPath $Journal.FullName -Encoding UTF8)
    $Depart = 0
    for ($i = 0; $i -lt $Lignes.Count; $i++) { if ($Lignes[$i] -like '*=== Debut test*') { $Depart = $i } }
    $Lignes[$Depart..($Lignes.Count - 1)] | ForEach-Object { Write-Host "    $_" }
}
if ($Code -ne 0) {
    Write-Host "Test en échec (code $Code). La tâche planifiée n'a pas été créée ni modifiée." -ForegroundColor Red
    if ($null -eq $Journal) { Write-Host "Aucun journal écrit : PowerShell n'a pas pu lancer le script (stratégie d'exécution imposée par GPO ou antivirus ?)." -ForegroundColor Red }
    Write-Host 'Corriger, puis relancer avec -GarderIdentifiants si le mot de passe est bon.'
    exit 1
}

# --- 4. Tâche planifiée ---
$Declencheur = New-ScheduledTaskTrigger -Daily -At ([datetime]::ParseExact($Heure, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture))
$Reglages = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 4) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$null = Register-ScheduledTask -TaskName $NomTache -Action (New-ActionSauvegarde) -Trigger $Declencheur -Principal $Principal -Settings $Reglages -Description 'Sauvegarde Mercator par API REST' -Force
Write-Host "4/4 Tâche « $NomTache » créée : tous les jours à $Heure." -ForegroundColor Green
Write-Host "Première sauvegarde immédiate : Start-ScheduledTask -TaskName '$NomTache'"
Write-Host "Journal : $Journaux"
