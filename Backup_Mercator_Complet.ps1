<#
.SYNOPSIS
    Sauvegarde Mercator via API REST, utilisable en tache planifiee sous le compte SYSTEM.
.DESCRIPTION
    Exporte les ressources GET de l API en JSON, CSV et HTML, ainsi que les rapports
    DOCX/XLSX. Cree un index de crise, un index historique, une synthese CSV,
    un controle JSON et une archive ZIP.

    La configuration est dans Mercator.config.psd1 et les identifiants dans
    mercator_cred.dat (cree par Installer_Tache_Mercator.ps1), a cote de ce script.

    Codes de sortie : 0 = succes, 1 = arret avant ou pendant l export, 2 = sauvegarde partielle.
.PARAMETER TestOnly
    Verifie configuration, identifiants, acces en ecriture et connexion API, sans rien exporter.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [string]$ConfigPath,
    [switch]$TestOnly
)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
# La barre de progression ralentit fortement les telechargements sous PowerShell 5.1.
$ProgressPreference = 'SilentlyContinue'

if ([string]::IsNullOrWhiteSpace($ConfigPath)) { $ConfigPath = Join-Path $PSScriptRoot 'Mercator.config.psd1' }
$CredPath = Join-Path $PSScriptRoot 'mercator_cred.dat'
$StartTime = Get-Date

# Journal permanent : il existe meme si le dossier de sauvegarde est inaccessible.
$LogRoot = Join-Path $PSScriptRoot 'Logs'
$MainLogFile = Join-Path $LogRoot ('BackupMercator_{0}.log' -f $StartTime.ToString('yyyy-MM'))
$LogFile = $null
if (-not (Test-Path -LiteralPath $LogRoot -PathType Container)) { $null = New-Item -ItemType Directory -Path $LogRoot -Force }

# REGLAGES TECHNIQUES
$JsonDepth = 100
$ApiDelayMilliseconds = 500
$ReportDelaySeconds = 5
$MaxRetryAttempts = $(if ($TestOnly) { 1 } else { 5 })
$InitialRetryDelaySeconds = 10
$MaximumRetryDelaySeconds = 120

$Endpoints = @(
    # Ecosysteme
    'entities','relations',

    # Metier du systeme d information
    'macro-processuses','processes','activities','operations','tasks','actors','information',

    # Applications
    'application-blocks','applications','application-services','application-modules',
    'databases','application-flows',

    # Administration
    'zone-admins','annuaires','forest-ads','domains','admin-users',

    # Infrastructure logique
    'networks','subnetworks','gateways','external-connected-entities',
    'network-switches','routers','security-devices','dhcp-servers','dnsservers',
    'clusters','logical-servers','backups','logical-flows','containers','certificates','vlans',

    # Infrastructure physique
    'sites','buildings','bays','zones','physical-servers','workstations',
    'storage-devices','peripherals','phones','physical-switches','physical-routers',
    'wifi-terminals','physical-security-devices','physical-links','wans','mans','lans',

    # Configuration et administration de Mercator
    'users','roles','cartographers','permissions','documents',

    # Requetes et ressources presentes sur l instance
    'queries','security-controls',

    # RGPD, graphes et perimetres (selon la version de Mercator)
    'data-processings','graphs','perimeters'
)

# Ressources facultatives : HTTP 403 (droit absent) ou 404 (route absente de la version installee)
# donne l etat IGNORE au lieu de ERREUR, et ne met pas la tache planifiee en echec.
# Retirer un nom de cette liste pour qu il redevienne obligatoire.
$OptionalEndpoints = @('zones','users','roles','cartographers','permissions','perimeters','data-processings','graphs')

# Rapports facultatifs : cve ne renvoie pas de fichier si aucun fournisseur CVE n est configure dans Mercator.
$OptionalReports = @('cve')

# Tous les rapports documentes sont testes. Le format DOCX/XLSX est detecte apres telechargement.
$Reports = @(
   #[pscustomobject]@{ Name='cartography';          Endpoint='report/cartography' },
    [pscustomobject]@{ Name='entities';             Endpoint='report/entities' },
    [pscustomobject]@{ Name='applicationsByBlocks'; Endpoint='report/applicationsByBlocks' },
    [pscustomobject]@{ Name='directory';            Endpoint='report/directory' },
    [pscustomobject]@{ Name='logicalServers';       Endpoint='report/logicalServers' },
    [pscustomobject]@{ Name='securityNeeds';        Endpoint='report/securityNeeds' },
    [pscustomobject]@{ Name='logicalServerConfigs'; Endpoint='report/logicalServerConfigs' },
    [pscustomobject]@{ Name='externalAccess';       Endpoint='report/externalAccess' },
    [pscustomobject]@{ Name='physicalInventory';    Endpoint='report/physicalInventory' },
    [pscustomobject]@{ Name='vlans';                Endpoint='report/vlans' },
    [pscustomobject]@{ Name='workstations';         Endpoint='report/workstations' },
    [pscustomobject]@{ Name='cve';                  Endpoint='report/cve' },
    [pscustomobject]@{ Name='activityList';         Endpoint='report/activityList' },
    [pscustomobject]@{ Name='activityReport';       Endpoint='report/activityReport' },
    [pscustomobject]@{ Name='impacts';              Endpoint='report/impacts' },
    [pscustomobject]@{ Name='rto';                  Endpoint='report/rto' }
)

# FONCTIONS
function Write-Log {
    param([Parameter(Mandatory=$true)][string]$Message,[ValidateSet('INFO','WARNING','ERROR')][string]$Level='INFO')
    $Line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),$Level,$Message
    Write-Host $Line
    foreach ($Target in @($MainLogFile,$LogFile)) {
        if ([string]::IsNullOrWhiteSpace($Target)) { continue }
        try { Add-Content -LiteralPath $Target -Value $Line -Encoding UTF8 } catch { Write-Warning $_.Exception.Message }
    }
}
function Get-RetryAfterSeconds {
    <# Delai demande par le serveur (en-tete Retry-After), 0 si absent. #>
    param([Parameter(Mandatory=$true)][Management.Automation.ErrorRecord]$ErrorRecord)
    try {
        $ResponseHeaders = $ErrorRecord.Exception.Response.Headers
        if ($ResponseHeaders -is [Net.WebHeaderCollection]) { $Raw = $ResponseHeaders['Retry-After'] }
        else { $Raw = $ResponseHeaders.RetryAfter.Delta.TotalSeconds }
        return [int]$Raw
    } catch { return 0 }
}
function Get-SavedCredential {
    <# Lit les identifiants chiffres par DPAPI avec la portee machine : lisibles par SYSTEM. #>
    param([Parameter(Mandatory=$true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Identifiants introuvables : $Path. Lancer Installer_Tache_Mercator.ps1." }
    Add-Type -AssemblyName System.Security
    try {
        $Bytes = [Convert]::FromBase64String([IO.File]::ReadAllText($Path).Trim())
        $Clear = [Security.Cryptography.ProtectedData]::Unprotect($Bytes,$null,[Security.Cryptography.DataProtectionScope]::LocalMachine)
        return ([Text.Encoding]::UTF8.GetString($Clear) | ConvertFrom-Json)
    } catch {
        throw "Identifiants illisibles : $Path. Le fichier doit etre cree sur ce serveur par Installer_Tache_Mercator.ps1. Detail : $($_.Exception.Message)"
    }
}
function Get-RequestOptions {
    <# Parametres communs a tous les appels HTTP. #>
    $Options = @{ TimeoutSec=$TimeoutSec; UseBasicParsing=$true; ErrorAction='Stop' }
    if (-not [string]::IsNullOrWhiteSpace($Proxy)) { $Options.Proxy = $Proxy }
    return $Options
}
function Write-Utf8File {
    param([Parameter(Mandatory=$true)][string]$Path,[Parameter(Mandatory=$true)][AllowEmptyString()][string]$Content)
    [IO.File]::WriteAllText($Path,$Content,(New-Object Text.UTF8Encoding($true)))
}
function ConvertTo-HtmlText {
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return '' }
    return [Net.WebUtility]::HtmlEncode([string]$Value)
}
function ConvertFrom-RichText {
    <# Texte lisible des champs mis en forme dans Mercator (<p>, <br>, listes). JSON et CSV gardent la valeur d origine. #>
    param([AllowNull()]$Value)
    $Tags='p|br|div|span|ul|ol|li|strong|b|em|i|u|s|a|h[1-6]|blockquote|pre|code|table|thead|tbody|tr|td|th|figure|figcaption|img|hr|sub|sup'
    if ($Value -isnot [string] -or $Value -notmatch "(?is)^\s*<($Tags)(\s[^>]*)?/?>.*>\s*$") { return $Value }
    $Text=[regex]::Replace($Value,'\s+',' ')
    $Text=[regex]::Replace($Text,'(?i)<li(\s[^>]*)?>','- ')
    $Text=[regex]::Replace($Text,'(?i)<br\s*/?>|</(p|div|li|h[1-6]|tr|blockquote|pre)>',"`n")
    $Text=[regex]::Replace($Text,'(?i)</t[dh]>',' ')
    $Text=[regex]::Replace($Text,"(?i)</?($Tags)(\s[^>]*)?/?>",'')
    $Text=[Net.WebUtility]::HtmlDecode($Text)
    return [regex]::Replace($Text,' *\n[ \n]*',"`n").Trim()
}
function Get-HttpStatusCode {
    param([Parameter(Mandatory=$true)][Management.Automation.ErrorRecord]$ErrorRecord)
    try { if ($null -ne $ErrorRecord.Exception.Response.StatusCode) { return [int]$ErrorRecord.Exception.Response.StatusCode } } catch {}
    return $null
}
function Get-HttpErrorBody {
    param([Parameter(Mandatory=$true)][Management.Automation.ErrorRecord]$ErrorRecord)
    if ($null -ne $ErrorRecord.ErrorDetails -and -not [string]::IsNullOrWhiteSpace($ErrorRecord.ErrorDetails.Message)) { return [string]$ErrorRecord.ErrorDetails.Message }
    try {
        $Response=$ErrorRecord.Exception.Response
        if ($null -eq $Response) { return '' }
        if ($Response.PSObject.Methods.Name -contains 'GetResponseStream') {
            $Stream=$Response.GetResponseStream(); if ($null -eq $Stream) { return '' }
            $Reader=New-Object IO.StreamReader($Stream)
            try { return $Reader.ReadToEnd() } finally { $Reader.Dispose(); $Stream.Dispose() }
        }
        if ($Response.PSObject.Properties.Name -contains 'Content') { return [string]$Response.Content }
    } catch {}
    return ''
}
function Get-ErrorText {
    param([Parameter(Mandatory=$true)][Management.Automation.ErrorRecord]$Record)
    $Text=$Record.Exception.Message; $Code=Get-HttpStatusCode $Record; $Body=Get-HttpErrorBody $Record
    if ($null -ne $Code) { $Text="HTTP $Code : $Text" }
    if (-not [string]::IsNullOrWhiteSpace($Body)) { if ($Body.Length -gt 500) { $Body=$Body.Substring(0,500)+'...' }; $Text+=" | $Body" }
    return $Text
}
function Invoke-WithRetry {
    <# Nouvelles tentatives sur erreur transitoire. RenewToken : reconnexion, une seule fois, si l API refuse le jeton (HTTP 401). #>
    param([Parameter(Mandatory=$true)][scriptblock]$Operation,[Parameter(Mandatory=$true)][string]$OperationName,[switch]$RenewToken)
    $Renewed=$false
    for ($Attempt=1; $Attempt -le $MaxRetryAttempts; $Attempt++) {
        try { return & $Operation }
        catch {
            $Code=Get-HttpStatusCode $_
            if ($RenewToken -and $Code -eq 401 -and -not $Renewed) {
                # Le jeton peut devenir invalide pendant l export, par exemple apres un redemarrage de Mercator.
                Write-Log "Jeton refuse pour $OperationName (HTTP 401) : nouvelle authentification." 'WARNING'
                $Renewed=$true; Connect-Mercator; $Attempt--; continue
            }
            $Transient=($null -eq $Code)-or($Code -eq 429)-or($Code -ge 500)
            if (-not $Transient -or $Attempt -ge $MaxRetryAttempts) { throw }
            $Delay=[int][Math]::Min($MaximumRetryDelaySeconds,($InitialRetryDelaySeconds*[Math]::Pow(2,$Attempt-1))+(Get-Random -Minimum 0 -Maximum 4))
            $Delay=[Math]::Max($Delay,[Math]::Min($MaximumRetryDelaySeconds,(Get-RetryAfterSeconds $_)+1))
            Write-Log "Erreur transitoire pour $OperationName (HTTP $Code) : $($_.Exception.Message) Reprise dans ${Delay}s." 'WARNING'
            Start-Sleep -Seconds $Delay
        }
    }
}
function Connect-Mercator {
    <# Demande un jeton a l API et le conserve dans $script:Token. #>
    $LoginBody=$null; $Credential=$null; $Auth=$null
    try {
        $Credential = Get-SavedCredential $CredPath
        $LoginBody = [Text.Encoding]::UTF8.GetBytes((@{login=$Credential.login;password=$Credential.password}|ConvertTo-Json))
        $LoginOptions = Get-RequestOptions
        $Auth = Invoke-WithRetry -OperationName 'authentification' -Operation {
            Invoke-RestMethod @LoginOptions -Uri "$ApiBase/login" -Method Post -Body $LoginBody -ContentType 'application/json; charset=utf-8' -Headers @{Accept='application/json'}
        }
        if ($null -eq $Auth -or $null -eq $Auth.PSObject.Properties['access_token'] -or [string]::IsNullOrWhiteSpace([string]$Auth.access_token)) { throw "Aucun access_token retourne. Verifier ApiBase : $ApiBase" }
        $script:Token = [string]$Auth.access_token
        Write-Log 'Authentification reussie'
    } finally { $LoginBody = $null; $Credential = $null; $Auth = $null }
}
function Save-ApiResponse {
    <# Telecharge une ressource de l API dans un fichier, sans modifier la reponse. #>
    param([Parameter(Mandatory=$true)][string]$Resource,[Parameter(Mandatory=$true)][string]$OutFile,[Parameter(Mandatory=$true)][string]$OperationName,[string]$Accept='application/json')
    $Params = Get-RequestOptions
    $Params.Uri = "$ApiBase/$Resource"
    $Params.OutFile = $OutFile
    Invoke-WithRetry -OperationName $OperationName -RenewToken -Operation {
        Invoke-WebRequest @Params -Headers @{Authorization="Bearer $script:Token";Accept=$Accept}
    } | Out-Null
}
function Read-JsonItems {
    param([Parameter(Mandatory=$true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return }
    $Data = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($Path,[Text.Encoding]::UTF8))
    Get-EndpointItems $Data | Where-Object { $null -ne $_ }
}
function Get-EndpointItems {
    param([AllowNull()]$ApiResult)
    if ($null -eq $ApiResult) { return @() }
    if ($ApiResult.PSObject.Properties.Name -contains 'data' -and $null -ne $ApiResult.data) { return @($ApiResult.data) }
    return @($ApiResult)
}
function ConvertTo-FlatObject {
    param([AllowNull()]$InputObject)
    if ($null -eq $InputObject) { return [pscustomobject]@{} }
    $Flat=[ordered]@{}
    foreach ($Property in $InputObject.PSObject.Properties) {
        $Value=$Property.Value
        if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { $Flat[$Property.Name]=$Value }
        else { $Flat[$Property.Name]=($Value|ConvertTo-Json -Depth $JsonDepth -Compress) }
    }
    return [pscustomobject]$Flat
}
function Get-OfficePackageType {
    <# Detecte le type reel du paquet Office telecharge. #>
    param([Parameter(Mandatory=$true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return [pscustomobject]@{IsValid=$false;Extension='';MimeType='';Reason='Fichier absent.'}
    }

    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $Archive=[IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $Names=@($Archive.Entries | ForEach-Object { $_.FullName })
            if ($Names -notcontains '[Content_Types].xml' -or $Names -notcontains '_rels/.rels') {
                return [pscustomobject]@{IsValid=$false;Extension='';MimeType='';Reason='Paquet Open XML incomplet.'}
            }

            if ($Names -contains 'word/document.xml') {
                $MainEntry='word/document.xml'
                $Extension='.docx'
                $MimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            }
            elseif ($Names -contains 'xl/workbook.xml') {
                $MainEntry='xl/workbook.xml'
                $Extension='.xlsx'
                $MimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            }
            else {
                return [pscustomobject]@{IsValid=$false;Extension='';MimeType='';Reason='Ni word/document.xml ni xl/workbook.xml dans le paquet.'}
            }

            $Entry=$Archive.GetEntry($MainEntry)
            $Stream=$Entry.Open()
            $Reader=New-Object IO.StreamReader($Stream)
            try {
                $Xml=New-Object Xml.XmlDocument
                $Xml.LoadXml($Reader.ReadToEnd())
            }
            finally {
                $Reader.Dispose()
                $Stream.Dispose()
            }
        }
        finally { $Archive.Dispose() }

        return [pscustomobject]@{IsValid=$true;Extension=$Extension;MimeType=$MimeType;Reason=''}
    }
    catch {
        return [pscustomobject]@{IsValid=$false;Extension='';MimeType='';Reason=$_.Exception.Message}
    }
}

function Get-BaseCss {
@'
:root{--main:#4F9B9F;--main-light:#BFDDDF;--dark:#595959;--ok:#ACE3D1;--ko:#EFB5B9;--bg:#f5f8f8;font-family:"Segoe UI",Arial,sans-serif}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:#303030}header{background:var(--main);color:#fff;padding:22px 30px;border-bottom:6px solid var(--main-light)}header h1{margin:0 0 6px}main{padding:22px 30px}.toolbar{display:flex;flex-wrap:wrap;gap:12px;align-items:center;margin-bottom:18px}.search{flex:1 1 300px;padding:11px;border:1px solid #aab5bd;border-radius:6px}.table-wrapper{overflow:auto;background:#fff;border:1px solid #d6dde2;border-radius:8px}table{border-collapse:collapse;width:100%;font-size:13px}th{background:var(--dark);color:#fff;text-align:left;padding:10px}td{padding:9px 10px;border-bottom:1px solid #e2e7ea;vertical-align:top;max-width:420px;overflow-wrap:break-word;white-space:pre-line}tbody tr:nth-child(even){background:#f5fafa}a{color:#356f72;font-weight:700;text-decoration:none;margin-right:12px}.status-ok,.status-skip,.status-error{display:inline-block;padding:4px 9px;border-radius:12px;font-weight:700}.status-ok{background:var(--ok);color:#174f3d}.status-skip{background:#f3e2ae;color:#5c4708}.status-error{background:var(--ko);color:#6d232b}.hidden{display:none}footer{margin-top:18px;color:#63747e;font-size:12px}@media(max-width:760px){header,main{padding:15px}.table-wrapper{border:0;background:transparent}table,thead,tbody,th,td,tr{display:block}thead{position:absolute;left:-9999px}tbody tr{background:#fff;border:1px solid #d6dde2;border-radius:8px;margin-bottom:10px}td{position:relative;padding-left:43%;min-height:35px}td:before{position:absolute;left:10px;width:38%;font-weight:700;color:#356f72;content:attr(data-label)}}
'@
}
function New-OfflineHtmlPage {
    param([string]$Endpoint,[array]$Items,[string]$OutputFile,[datetime]$ExportDate)
    $Rows=New-Object Text.StringBuilder
    if ($Items.Count -eq 0) { $Columns=@('Information');$null=$Rows.AppendLine('<tr><td data-label="Information">Aucun element retourne par API.</td></tr>') }
    else {
        $FlatItems=@(foreach($Item in $Items){ConvertTo-FlatObject $Item})
        $Columns=@($FlatItems|ForEach-Object{$_.PSObject.Properties.Name}|Select-Object -Unique)
        foreach($Item in $FlatItems){$null=$Rows.AppendLine('<tr>');foreach($Column in $Columns){$P=$Item.PSObject.Properties[$Column];$V=if($null -eq $P -or $null -eq $P.Value){''}else{ConvertTo-HtmlText (ConvertFrom-RichText $P.Value)};$EncodedColumn=ConvertTo-HtmlText $Column;$null=$Rows.AppendLine('<td data-label="'+$EncodedColumn+'">'+$V+'</td>')};$null=$Rows.AppendLine('</tr>')}
    }
    $Headers=@($Columns|ForEach-Object{'<th>'+(ConvertTo-HtmlText $_)+'</th>'}) -join ''
    $Title=ConvertTo-HtmlText $Endpoint
    $Html=@"
<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Mercator - $Title</title><style>$(Get-BaseCss)</style></head><body><header><h1>Mercator : $Title</h1><p>Export du $($ExportDate.ToString('dd/MM/yyyy HH:mm:ss'))</p></header><main><div class="toolbar"><a href="../index.html">Index de crise</a><a href="../../index.html">Historique</a><a href="../JSON/$Endpoint.json">JSON</a><a href="../CSV/$Endpoint.csv">CSV</a><input id="q" class="search" placeholder="Rechercher..." oninput="f()"></div><div class="table-wrapper"><table id="t"><thead><tr>$Headers</tr></thead><tbody>$($Rows.ToString())</tbody></table></div><footer>Export Mercator hors ligne.</footer></main><script>function f(){var q=document.getElementById('q').value.toLowerCase();document.querySelectorAll('#t tbody tr').forEach(function(r){r.classList.toggle('hidden',!r.textContent.toLowerCase().includes(q));});}</script></body></html>
"@
    Write-Utf8File $OutputFile $Html
}
function Format-Minutes {
    <# RTO et RPO sont en minutes dans l API : 240 donne 4 h. #>
    param([AllowNull()]$Minutes)
    if ($null -eq $Minutes -or [string]$Minutes -notmatch '^\d+$' -or [int]$Minutes -eq 0) { return '' }
    $M=[int]$Minutes; $Parts=@()
    if ($M -ge 1440) { $Parts+=('{0} j' -f [Math]::Floor($M/1440)) }
    if (($M % 1440) -ge 60) { $Parts+=('{0} h' -f [Math]::Floor(($M % 1440)/60)) }
    if ($M % 60) { $Parts+=('{0} min' -f ($M % 60)) }
    return $Parts -join ' '
}
function Get-LinkedText {
    <# Remplace la liste d identifiants d une fiche par des libelles, un par ligne. #>
    param([AllowNull()]$Item,[string]$Property,[hashtable]$Labels)
    if ($null -eq $Item.PSObject.Properties[$Property]) { return '' }
    $Names=@(foreach($Id in @($Item.$Property)){ if($null -eq $Id){continue}; if($Labels.ContainsKey([string]$Id)){$Labels[[string]$Id]}else{"id $Id"} })
    return ($Names | Sort-Object) -join "`n"
}
function New-DependencyTable {
    param([string]$Title,[array]$Rows)
    if ($Rows.Count -eq 0) { return "<h2>$Title</h2><p>Aucun &eacute;l&eacute;ment.</p>" }
    $Columns=@($Rows[0].PSObject.Properties.Name)
    # Le script reste en ASCII : les accents affiches passent par des entites HTML.
    $Titles=@{'Bases de donnees'='Bases de donn&eacute;es';'Entites et contacts'='Entit&eacute;s et contacts';'Systeme'='Syst&egrave;me'}
    $Shown=@{}; foreach($Column in $Columns){$Shown[$Column]=$(if($Titles.ContainsKey($Column)){$Titles[$Column]}else{ConvertTo-HtmlText $Column})}
    $Html=New-Object Text.StringBuilder
    $null=$Html.Append("<h2>$Title</h2><div class=`"table-wrapper`"><table><thead><tr>"+(@($Columns|ForEach-Object{'<th>'+$Shown[$_]+'</th>'}) -join '')+'</tr></thead><tbody>')
    foreach($Row in $Rows){$null=$Html.Append('<tr>');foreach($Column in $Columns){$null=$Html.Append('<td data-label="'+$Shown[$Column]+'">'+(ConvertTo-HtmlText $Row.$Column)+'</td>')};$null=$Html.AppendLine('</tr>')}
    return $Html.ToString()+'</tbody></table></div>'
}
function New-DependencyPage {
    param([array]$Applications,[array]$Servers,[string]$OutputFile,[datetime]$ExportDate)
    $Html=@"
<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Mercator - D&eacute;pendances</title><style>$(Get-BaseCss)</style></head><body><header><h1>D&eacute;pendances du syst&egrave;me d'information</h1><p>Export du $($ExportDate.ToString('dd/MM/yyyy HH:mm:ss'))</p></header><main><div class="toolbar"><a href="../index.html">Index de crise</a><a href="../../index.html">Historique</a><input id="q" class="search" placeholder="Application, serveur, adresse IP, prestataire..." oninput="f()"></div>$(New-DependencyTable 'Applications' $Applications)$(New-DependencyTable 'Serveurs' $Servers)<footer>Export Mercator hors ligne. RTO : dur&eacute;e d'interruption maximale. RPO : perte de donn&eacute;es maximale.</footer></main><script>function f(){var q=document.getElementById('q').value.toLowerCase();document.querySelectorAll('tbody tr').forEach(function(r){r.classList.toggle('hidden',!r.textContent.toLowerCase().includes(q));});}</script></body></html>
"@
    Write-Utf8File $OutputFile $Html
}
function New-CrisisIndex {
    param([array]$Results,[string]$OutputFile,[datetime]$StartDate,[datetime]$EndDate)
    $Rows=New-Object Text.StringBuilder
    foreach($R in $Results){
        # Tableau simple volontairement utilise pour eviter ArgumentException sur List[string].
        $Links=@()
        foreach($Property in @('Html','Json','Csv','Report')){
            $Value=''
            if($R.PSObject.Properties.Name -contains $Property){$Value=[string]$R.$Property}
            if(-not[string]::IsNullOrWhiteSpace($Value)){$Href=$Value.Replace('\','/');$Links+=('<a href="'+(ConvertTo-HtmlText $Href)+'">'+$Property+'</a>')}
        }
        $Class=switch($R.Status){'OK'{'status-ok'}'IGNORE'{'status-skip'}default{'status-error'}}
        $EndpointHtml=ConvertTo-HtmlText $R.Endpoint;$StatusHtml=ConvertTo-HtmlText $R.Status;$ErrorHtml=ConvertTo-HtmlText $R.Error;$LinksHtml=$Links -join ' ';$null=$Rows.AppendLine('<tr><td data-label="Endpoint">'+$EndpointHtml+'</td><td data-label="Etat"><span class="'+$Class+'">'+$StatusHtml+'</span></td><td data-label="Elements">'+[string]$R.Count+'</td><td data-label="Fichiers">'+$LinksHtml+'</td><td data-label="Observation">'+$ErrorHtml+'</td></tr>')
    }
    $DependencyLink=$(if(@($Results|Where-Object{$_.Endpoint -eq 'dependances' -and $_.Status -eq 'OK'}).Count){'<a href="HTML/dependances.html">D&eacute;pendances</a>'}else{''})
    $Success=@($Results|Where-Object{$_.Status -eq 'OK'}).Count;$Ignored=@($Results|Where-Object{$_.Status -eq 'IGNORE'}).Count;$Failed=$Results.Count-$Success-$Ignored
    $Html=@"
<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Mercator - Index de crise</title><style>$(Get-BaseCss)</style></head><body><header><h1>Index de crise Mercator</h1><p>Export du $($EndDate.ToString('dd/MM/yyyy HH:mm:ss'))</p></header><main><div class="toolbar"><input id="q" class="search" placeholder="Rechercher..." oninput="f()">$DependencyLink<a href="../index.html">Historique global</a><a href="synthese.csv">Synthese CSV</a></div><div class="table-wrapper"><table id="t"><thead><tr><th>Endpoint</th><th>Etat</th><th>Elements</th><th>Fichiers</th><th>Observation</th></tr></thead><tbody>$($Rows.ToString())</tbody></table></div><footer>$Success succes, $Ignored ignore(s), $Failed erreur(s). Debut $($StartDate.ToString('dd/MM/yyyy HH:mm:ss')).</footer></main><script>function f(){var q=document.getElementById('q').value.toLowerCase();document.querySelectorAll('#t tbody tr').forEach(function(r){r.classList.toggle('hidden',!r.textContent.toLowerCase().includes(q));});}</script></body></html>
"@
    Write-Utf8File $OutputFile $Html
}
function New-GlobalIndex {
    param([string]$Root,[string]$OutputFile)
    $Rows=New-Object Text.StringBuilder
    Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue|Where-Object{$_.Name -match '^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$'}|Sort-Object Name -Descending|ForEach-Object{if(Test-Path (Join-Path $_.FullName 'index.html')){$FolderName=ConvertTo-HtmlText $_.Name;$null=$Rows.AppendLine('<tr><td>'+$FolderName+'</td><td><a href="'+$FolderName+'/index.html">Index de crise</a></td></tr>')}}
    $Html=@"
<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>Mercator - Historique</title><style>$(Get-BaseCss)</style></head><body><header><h1>Historique des sauvegardes Mercator</h1></header><main><div class="table-wrapper"><table><thead><tr><th>Sauvegarde</th><th>Acces</th></tr></thead><tbody>$($Rows.ToString())</tbody></table></div></main></body></html>
"@
    Write-Utf8File $OutputFile $Html
}

# EXECUTION
# Toute erreur non prevue est journalisee : une tache planifiee n affiche rien a l ecran.
trap { Write-Log ("Arret inattendu, ligne {0} : {1}" -f $_.InvocationInfo.ScriptLineNumber,(Get-ErrorText $_)) 'ERROR'; exit 1 }

$Identity = [Security.Principal.WindowsIdentity]::GetCurrent().Name
Write-Log ('=== Debut {0} Mercator (compte {1}, PowerShell {2}) ===' -f $(if($TestOnly){'test'}else{'sauvegarde'}),$Identity,$PSVersionTable.PSVersion)

# 1. Configuration
try {
    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) { throw "Fichier absent : $ConfigPath" }
    $Config = Import-PowerShellDataFile -LiteralPath $ConfigPath
    foreach ($Key in @('ApiBase','BackupRoot','TimeoutSec','RetentionDays','CreateZip','RemoveFolderAfterZip','Proxy')) {
        if (-not $Config.ContainsKey($Key)) { throw "Parametre manquant : $Key" }
    }
    $ApiBase = ([string]$Config.ApiBase).Trim().TrimEnd('/')
    $BackupRoot = ([string]$Config.BackupRoot).Trim()
    $TimeoutSec = [int]$Config.TimeoutSec
    $RetentionDays = [int]$Config.RetentionDays
    $CreateZip = [bool]$Config.CreateZip
    $RemoveFolderAfterZip = [bool]$Config.RemoveFolderAfterZip
    $Proxy = [string]$Config.Proxy
    if ($ApiBase -notmatch '^https?://[^/]+.*/api$' -or $ApiBase -match 'A_COMPLETER') { throw "ApiBase invalide : '$ApiBase'. Attendu : https://serveur/api" }
    if ($BackupRoot -notmatch '^([A-Za-z]:\\|\\\\)' -or $BackupRoot -match 'A_COMPLETER') { throw "BackupRoot invalide : '$BackupRoot'. Attendu : un chemin complet." }
} catch { Write-Log "Configuration : $($_.Exception.Message)" 'ERROR'; exit 1 }
if ($ApiBase -like 'http://*') { Write-Log 'ApiBase est en HTTP : le mot de passe circule en clair sur le reseau.' 'WARNING' }

# 2. Ecriture dans le dossier de sauvegarde
try {
    if ($BackupRoot -match '^[A-Za-z]:' -and -not (Test-Path -LiteralPath $BackupRoot.Substring(0,3))) {
        throw "le lecteur $($BackupRoot.Substring(0,2)) n existe pas pour ce compte. Un lecteur reseau mappe est invisible pour SYSTEM : utiliser le chemin \\serveur\partage."
    }
    if (-not (Test-Path -LiteralPath $BackupRoot -PathType Container)) { $null = New-Item -ItemType Directory -Path $BackupRoot -Force }
    $Probe = Join-Path $BackupRoot ('.test_{0}.tmp' -f [guid]::NewGuid())
    [IO.File]::WriteAllText($Probe,'test')
    Remove-Item -LiteralPath $Probe -Force
    Write-Log "Ecriture possible dans $BackupRoot"
} catch {
    $Hint = $(if ($BackupRoot -like '\\*') { " SYSTEM se presente sur le reseau avec le compte ordinateur $env:COMPUTERNAME`$ : lui donner le droit Modifier sur le partage ET sur le dossier." } else { '' })
    Write-Log "Dossier de sauvegarde inaccessible : $($_.Exception.Message)$Hint" 'ERROR'; exit 1
}

# 3. Authentification
# Windows ancien : TLS 1.2 n est pas actif par defaut. La valeur 0 laisse Windows choisir.
if ([int][Net.ServicePointManager]::SecurityProtocol -ne 0) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
}
$Token = $null
try { Connect-Mercator
} catch {
    $Hint = ''
    if ($_.Exception -is [Net.WebException] -and $_.Exception.Status -eq [Net.WebExceptionStatus]::TrustFailure) {
        $Hint = ' Certificat non approuve pour ce compte : importer l autorite de certification dans le magasin de l ORDINATEUR LOCAL (certlm.msc, Autorites de certification racines de confiance), pas dans celui de l utilisateur.'
    }
    Write-Log ("Echec authentification : {0}{1}" -f (Get-ErrorText $_),$Hint) 'ERROR'; exit 1
}

if ($TestOnly) { Write-Log '=== Test reussi ==='; exit 0 }

# 4. Dossiers, crees seulement une fois la connexion etablie
$DateStamp = $StartTime.ToString('yyyy-MM-dd_HH-mm-ss')
$ExportPath = Join-Path $BackupRoot $DateStamp
$JsonPath = Join-Path $ExportPath 'JSON'
$CsvPath = Join-Path $ExportPath 'CSV'
$HtmlPath = Join-Path $ExportPath 'HTML'
$ReportPath = Join-Path $ExportPath 'RAPPORTS'
$ErrorPath = Join-Path $ExportPath 'ERRORS'
$IndexFile = Join-Path $ExportPath 'index.html'
$SummaryCsvFile = Join-Path $ExportPath 'synthese.csv'
$ControlFile = Join-Path $ExportPath 'controle.json'
$ZipFile = Join-Path $BackupRoot ('Mercator_{0}.zip' -f $DateStamp)
$GlobalIndexFile = Join-Path $BackupRoot 'index.html'
foreach ($Directory in @($ExportPath,$JsonPath,$CsvPath,$HtmlPath,$ReportPath,$ErrorPath)) { $null = New-Item -ItemType Directory -Path $Directory -Force }
$LogFile = Join-Path $ExportPath 'BackupMercator.log'

$Results = New-Object 'System.Collections.Generic.List[object]'
function Add-Result {
    param([string]$Endpoint,[string]$Status,[int]$Count=0,[datetime]$Begin,[string]$Json='',[string]$Csv='',[string]$Html='',[string]$Report='',[string]$ErrorText='')
    $Results.Add([pscustomobject]@{Endpoint=$Endpoint;Status=$Status;Count=$Count;Duration=[Math]::Round(((Get-Date)-$Begin).TotalSeconds,2);Json=$Json;Csv=$Csv;Html=$Html;Report=$Report;Error=$ErrorText})
}

# 5. Ressources
foreach ($Endpoint in $Endpoints) {
    $Begin = Get-Date
    $JsonFile = Join-Path $JsonPath "$Endpoint.json"; $CsvFile = Join-Path $CsvPath "$Endpoint.csv"; $HtmlFile = Join-Path $HtmlPath "$Endpoint.html"
    try {
        Write-Log "Export API $Endpoint"
        # La reponse est enregistree telle quelle : le JSON sauvegarde est exactement celui de l API.
        Save-ApiResponse -Resource $Endpoint -OutFile $JsonFile -OperationName "API $Endpoint"
        $Items = @(Read-JsonItems $JsonFile)
        if ($Items.Count -gt 0) { @(foreach($Item in $Items){ConvertTo-FlatObject $Item}) | Export-Csv -LiteralPath $CsvFile -Delimiter ';' -NoTypeInformation -Encoding UTF8 }
        else { Write-Utf8File $CsvFile "Information`r`nAucun element retourne par API" }
        New-OfflineHtmlPage $Endpoint $Items $HtmlFile (Get-Date)
        Add-Result -Endpoint $Endpoint -Status 'OK' -Count $Items.Count -Begin $Begin -Json "JSON\$Endpoint.json" -Csv "CSV\$Endpoint.csv" -Html "HTML\$Endpoint.html"
    } catch {
        $ErrorText = Get-ErrorText $_; $Code = Get-HttpStatusCode $_
        Remove-Item -Path $JsonFile,$CsvFile,$HtmlFile -Force -ErrorAction SilentlyContinue
        if ($OptionalEndpoints -contains $Endpoint -and @(403,404) -contains $Code) {
            Add-Result -Endpoint $Endpoint -Status 'IGNORE' -Begin $Begin -ErrorText $ErrorText
            Write-Log "Ignore $Endpoint : $ErrorText" 'WARNING'
        } else {
            Add-Result -Endpoint $Endpoint -Status 'ERREUR' -Begin $Begin -ErrorText $ErrorText
            Write-Log "Erreur $Endpoint : $ErrorText" 'ERROR'
        }
    } finally { Start-Sleep -Milliseconds $ApiDelayMilliseconds }
}

# 6. Dependances : les listes de l API ne contiennent pas les liens, il faut lire chaque fiche.
$Begin = Get-Date
$DetailFile = Join-Path $JsonPath 'dependances.download'
try {
    Write-Log 'Export des dependances'
    $Details = @{}
    foreach ($Resource in @('applications','logical-servers')) {
        if (-not (Test-Path -LiteralPath (Join-Path $JsonPath "$Resource.json") -PathType Leaf)) { throw "Liste $Resource absente : dependances impossibles a etablir." }
        $Details[$Resource] = @(foreach ($Item in @(Read-JsonItems (Join-Path $JsonPath "$Resource.json"))) {
            Save-ApiResponse -Resource "$Resource/$($Item.id)" -OutFile $DetailFile -OperationName "fiche $Resource/$($Item.id)"
            Read-JsonItems $DetailFile
            Start-Sleep -Milliseconds $ApiDelayMilliseconds
        })
    }
    $Labels = @{}
    foreach ($Resource in @('entities','processes','databases','physical-servers','applications','logical-servers')) {
        $Labels[$Resource] = @{}
        foreach ($Item in @(Read-JsonItems (Join-Path $JsonPath "$Resource.json"))) {
            $Extra = ''
            if ($Resource -eq 'entities' -and $null -ne $Item.PSObject.Properties['contact_point']) { $Extra = [string](ConvertFrom-RichText $Item.contact_point) }
            if ($Resource -like '*-servers' -and $null -ne $Item.PSObject.Properties['address_ip']) { $Extra = [string]$Item.address_ip }
            $Labels[$Resource][[string]$Item.id] = [string]$Item.name + $(if ([string]::IsNullOrWhiteSpace($Extra)) { '' } else { " ($($Extra.Replace("`n",', ')))" })
        }
    }
    $AppRows = @($Details['applications'] | Sort-Object name | ForEach-Object { [pscustomobject][ordered]@{
        'Application'=$_.name
        'Processus'=Get-LinkedText $_ 'processes' $Labels['processes']
        'Serveurs'=Get-LinkedText $_ 'logical_servers' $Labels['logical-servers']
        'Bases de donnees'=Get-LinkedText $_ 'databases' $Labels['databases']
        'Entites et contacts'=Get-LinkedText $_ 'entities' $Labels['entities']
        'RTO'=$(if ($null -ne $_.PSObject.Properties['rto']) { Format-Minutes $_.rto })
        'RPO'=$(if ($null -ne $_.PSObject.Properties['rpo']) { Format-Minutes $_.rpo })
    } })
    $ServerRows = @($Details['logical-servers'] | Sort-Object name | ForEach-Object { [pscustomobject][ordered]@{
        'Serveur'=$_.name
        'Adresse IP'=$_.address_ip
        'Systeme'=$_.operating_system
        'Applications'=Get-LinkedText $_ 'applications' $Labels['applications']
        'Bases de donnees'=Get-LinkedText $_ 'databases' $Labels['databases']
        'Serveurs physiques'=Get-LinkedText $_ 'physical_servers' $Labels['physical-servers']
    } })
    New-DependencyPage -Applications $AppRows -Servers $ServerRows -OutputFile (Join-Path $HtmlPath 'dependances.html') -ExportDate (Get-Date)
    Write-Utf8File (Join-Path $JsonPath 'dependances.json') (ConvertTo-Json -InputObject $Details -Depth $JsonDepth)
    Add-Result -Endpoint 'dependances' -Status 'OK' -Count ($AppRows.Count + $ServerRows.Count) -Begin $Begin -Json 'JSON\dependances.json' -Html 'HTML\dependances.html'
} catch {
    $ErrorText = Get-ErrorText $_
    Add-Result -Endpoint 'dependances' -Status 'ERREUR' -Begin $Begin -ErrorText $ErrorText
    Write-Log "Erreur dependances : $ErrorText" 'ERROR'
} finally { Remove-Item -LiteralPath $DetailFile -Force -ErrorAction SilentlyContinue }

# 7. Rapports Office
foreach ($Report in $Reports) {
    Start-Sleep -Seconds $ReportDelaySeconds
    $Begin = Get-Date
    $TempFile = Join-Path $ReportPath ($Report.Name + '.download')
    $InvalidPackage = $false
    try {
        Write-Log "Export rapport $($Report.Endpoint)"
        Save-ApiResponse -Resource $Report.Endpoint -OutFile $TempFile -OperationName "rapport $($Report.Name)" -Accept 'application/vnd.openxmlformats-officedocument.wordprocessingml.document, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/octet-stream'

        $Package = Get-OfficePackageType -Path $TempFile
        if (-not $Package.IsValid) {
            $InvalidPackage = $true
            $DiagnosticFile = Join-Path $ErrorPath ($Report.Name + '.error.txt')
            $Preview = ''
            try {
                $Bytes = [IO.File]::ReadAllBytes($TempFile)
                $Length = [Math]::Min($Bytes.Length,4000)
                if ($Length -gt 0) { $Preview = [Text.Encoding]::UTF8.GetString($Bytes,0,$Length) }
            } catch {}
            Write-Utf8File -Path $DiagnosticFile -Content ("Raison : " + $Package.Reason + "`r`n`r`nApercu :`r`n" + $Preview)
            throw "Rapport Office invalide : $($Package.Reason). Diagnostic : $DiagnosticFile"
        }
        $FinalFileName = $Report.Name + $Package.Extension
        Move-Item -LiteralPath $TempFile -Destination (Join-Path $ReportPath $FinalFileName) -Force
        Add-Result -Endpoint $Report.Endpoint -Status 'OK' -Count 1 -Begin $Begin -Report "RAPPORTS\$FinalFileName"
        Write-Log "OK : rapport $($Report.Name) | format $($Package.Extension)"
    } catch {
        $ErrorText = Get-ErrorText $_; $Code = Get-HttpStatusCode $_
        Remove-Item -LiteralPath $TempFile -Force -ErrorAction SilentlyContinue
        if ($OptionalReports -contains $Report.Name -and ($InvalidPackage -or @(403,404) -contains $Code)) {
            Add-Result -Endpoint $Report.Endpoint -Status 'IGNORE' -Begin $Begin -ErrorText $ErrorText
            Write-Log "Ignore rapport $($Report.Name) : $ErrorText" 'WARNING'
        } else {
            Add-Result -Endpoint $Report.Endpoint -Status 'ERREUR' -Begin $Begin -ErrorText $ErrorText
            Write-Log "Erreur rapport $($Report.Name) : $ErrorText" 'ERROR'
        }
    }
}
$Token = $null

# 8. Index, synthese et controle
$EndTime = Get-Date
$ResultsArray = @($Results | ForEach-Object { $_ })
$ResultsArray | Export-Csv -LiteralPath $SummaryCsvFile -Delimiter ';' -NoTypeInformation -Encoding UTF8
New-CrisisIndex -Results $ResultsArray -OutputFile $IndexFile -StartDate $StartTime -EndDate $EndTime

$Success = @($ResultsArray | Where-Object { $_.Status -eq 'OK' }).Count
$Ignored = @($ResultsArray | Where-Object { $_.Status -eq 'IGNORE' }).Count
$Failed = $ResultsArray.Count - $Success - $Ignored
$TotalObjects = 0
foreach ($R in $ResultsArray) { $TotalObjects += [int]$R.Count }
$Control = [ordered]@{exportDate=$EndTime.ToString('o');apiBase=$ApiBase;account=$Identity;successfulExports=$Success;ignoredExports=$Ignored;failedExports=$Failed;totalObjects=$TotalObjects;durationSeconds=[Math]::Round(($EndTime-$StartTime).TotalSeconds,2);status=$(if($Failed -eq 0){'SUCCESS'}else{'PARTIAL'})}
Write-Utf8File $ControlFile ($Control | ConvertTo-Json -Depth 10)
Write-Log "Resultat : $Success succes, $Ignored ignore(s), $Failed echec(s)"

# 9. Archive
$OverallFailure = ($Failed -gt 0)
$ZipCreated = $false
if ($CreateZip) {
    try {
        Compress-Archive -Path (Join-Path $ExportPath '*') -DestinationPath $ZipFile -CompressionLevel Optimal -Force -ErrorAction Stop
        $ZipCreated = $true
        Write-Log "Archive creee : $ZipFile"
    } catch { $OverallFailure = $true; Write-Log "Erreur ZIP : $($_.Exception.Message)" 'ERROR' }
}

# 10. Purge, seulement apres une sauvegarde complete : une serie d echecs n efface pas les bonnes sauvegardes.
if ($RetentionDays -gt 0) {
    if ($OverallFailure) { Write-Log 'Purge des anciennes sauvegardes reportee : cette sauvegarde est incomplete.' 'WARNING' }
    else {
        $Limit = (Get-Date).AddDays(-$RetentionDays)
        $Old = @(Get-ChildItem -LiteralPath $BackupRoot | Where-Object {
            $_.LastWriteTime -lt $Limit -and $_.FullName -ne $ExportPath -and
            $(if ($_.PSIsContainer) { $_.Name -match '^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$' } else { $_.Name -match '^Mercator_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.zip$' })
        })
        foreach ($Entry in $Old) {
            try { Remove-Item -LiteralPath $Entry.FullName -Recurse -Force; Write-Log "Purge : $($Entry.Name)" }
            catch { Write-Log "Purge impossible de $($Entry.Name) : $($_.Exception.Message)" 'WARNING' }
        }
    }
}
if ($RemoveFolderAfterZip -and $ZipCreated) { $LogFile = $null; Remove-Item -LiteralPath $ExportPath -Recurse -Force }
New-GlobalIndex $BackupRoot $GlobalIndexFile

$ExitCode = $(if ($OverallFailure) { 2 } else { 0 })
Write-Log "=== Fin sauvegarde Mercator (code $ExitCode) ==="
exit $ExitCode
