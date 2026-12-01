<#
.SYNOPSIS
    Simulateur local de l'API d'intégration Power BI (développement et recette uniquement).

.DESCRIPTION
    Reproduit le contrat confirmé par l'équipe backend (Azure Function basée sur le tutoriel Microsoft
    « Embed for your customers », App Owns Data) :

      GET /api/getEmbedToken?reportId=<GUID>
          -> { reportId, reportName, embedUrl, embedToken, expiration }
      GET /api/reports                      (mode portail de la WebPart)
          -> { reports: [ { reportId, reportName, category, order } ] }


    Mode portail : /api/reports renvoie 14 rapports FICTIFS répartis en 3 thématiques (maquette du portail client).
    Chacun affiche, sous son nom fictif, l'un des vrais rapports de l'espace de travail de test.

    - un vrai Embed Token en lecture seule est généré auprès de Power BI à CHAQUE appel (chargement et
      renouvellement), avec votre compte au lieu d'un principal de service ;
    - l'en-tête Authorization: Bearer est exigé (401 sinon) ; le jeton n'est pas validé, faute de jeton
      Entra ID en local ;
    - le paramètre reportId est obligatoire (400 sinon) et contrôlé côté serveur : seuls les rapports de
      l'espace de travail sont autorisés (404 sinon) ;
    - CORS pour les origines https://*.sharepoint.com et https://localhost, requête préliminaire OPTIONS sans authentification ;
    - erreurs au format de l'exemple Microsoft { status, error } ;
    - journal des appels dans la console, sans aucun jeton.

    Au premier lancement, l'espace de travail « Visionneuse Power BI - Tests » est créé et le rapport
    d'exemple Microsoft dev/samples/AdventureWorks Sales.pbix (données fictives) y est publié.

    Prérequis : compte Power BI Pro, PPU ou essai gratuit (création d'un espace de travail).
    Arrêt : Ctrl+C.

.PARAMETER Port
    Port d'écoute (7071, port par défaut des Azure Functions en local).

.PARAMETER TokenLifetimeMinutes
    Durée de vie des Embed Tokens générés. 10 permet d'observer un renouvellement au bout d'environ 5 minutes.

.PARAMETER SimulateErrors
    Ajoute des ID de rapports de test renvoyant 403, 404, 503 ou retirant l'accès au premier renouvellement.

.PARAMETER PbixPath
    Publie (ou remplace, sous le même identifiant) ce fichier .pbix dans l'espace de travail de test avant de démarrer.

.EXAMPLE
    ./tools/Start-BackendSimulator.ps1
    ./tools/Start-BackendSimulator.ps1 -TokenLifetimeMinutes 10 -SimulateErrors
    ./tools/Start-BackendSimulator.ps1 -PbixPath "C:\Rapports\MonRapport.pbix"
#>
[CmdletBinding()]
param(
    [int] $Port = 7071,
    [ValidateRange(5, 600)] [int] $TokenLifetimeMinutes = 60,
    [switch] $SimulateErrors,
    [string] $PbixPath
)

$ErrorActionPreference = 'Stop'
# Masque les traces MSAL du module Power BI, très verbeuses.
$WarningPreference = 'SilentlyContinue'

$WorkspaceName = 'Visionneuse Power BI - Tests'
$SamplePbixPath = Join-Path $PSScriptRoot '..\dev\samples\AdventureWorks Sales.pbix'
$SamplePbixUrl = 'https://raw.githubusercontent.com/microsoft/powerbi-desktop-samples/main/AdventureWorks%20Sales%20Sample/AdventureWorks%20Sales.pbix'
$AllowedOrigin = '^https://([a-z0-9-]+\.sharepoint\.com|localhost(:\d+)?)$'

$TestReports = [ordered]@{
    'test-acces-refuse'  = '[Test] Accès refusé (403)'
    'test-rapport-supprime' = '[Test] Rapport supprimé (404)'
    'test-indisponible'  = '[Test] Service indisponible (503)'
    'test-perte-droits'  = '[Test] Droits retirés au renouvellement (403)'
}
$CallCounts = @{}

# Catalogue fictif du mode portail : ID fixes (liens ?rapport=… stables d'un lancement à l'autre).
$PortalReports = @(
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000001'; name = 'Indicateurs de Gestion Santé Prévoyance'; category = 'Qualité de gestion' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000002'; name = 'Indicateurs téléphoniques'; category = 'Qualité de gestion' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000003'; name = 'Qualité des outils SI'; category = 'Qualité de gestion' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000004'; name = 'Suivi des Affiliations'; category = 'Affiliation' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000005'; name = 'Suivi des Permanences'; category = 'Affiliation' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000006'; name = 'Suivi géographique'; category = 'Affiliation' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000007'; name = 'Analyse démographique et tarifaire'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000008'; name = 'Suivi des Prestations'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000009'; name = 'Suivi des Cotisations'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000010'; name = 'Personnes Protégées en Santé'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000011'; name = 'Personnes Protégées en Prévoyance'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000012'; name = 'Suivi des Sinistres Prévoyance'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000013'; name = 'Équilibre technique des contrats'; category = 'Maitrise financière' }
    @{ id = '0b6f1c2e-1a01-4c5e-9a11-000000000014'; name = 'Suivi des Provisions'; category = 'Maitrise financière' }
)

# --- Connexion et préparation de l'espace de travail -------------------------------------------------------

if (-not (Get-Module -ListAvailable -Name MicrosoftPowerBIMgmt.Profile)) {
    Write-Host 'Installation du module MicrosoftPowerBIMgmt (portée utilisateur)...'
    Install-Module MicrosoftPowerBIMgmt -Scope CurrentUser -Force -AllowClobber
}
Import-Module MicrosoftPowerBIMgmt.Profile

Write-Host 'Connexion à Power BI (fenêtre de connexion Microsoft)...'
Connect-PowerBIServiceAccount | Out-Null

function Get-WorkspaceReports {
    (Invoke-PowerBIRestMethod -Method Get -Url "groups/$($script:Workspace.id)/reports" | ConvertFrom-Json).value
}

# Import par l'API REST (multipart) plutôt que New-PowerBIReport, qui masque le motif des refus.
function Publish-Pbix([string] $Path) {
    $fullPath = (Resolve-Path $Path).Path
    $name = [System.IO.Path]::GetFileNameWithoutExtension($fullPath)
    Write-Host "Publication de « $name » dans « $WorkspaceName » (peut prendre une minute)..."

    $boundary = [guid]::NewGuid().ToString()
    $encoding = [System.Text.Encoding]::UTF8
    $head = $encoding.GetBytes("--$boundary`r`nContent-Disposition: form-data; name=`"file`"; filename=`"$name.pbix`"`r`nContent-Type: application/octet-stream`r`n`r`n")
    $tail = $encoding.GetBytes("`r`n--$boundary--`r`n")
    $file = [System.IO.File]::ReadAllBytes($fullPath)
    $body = New-Object byte[] ($head.Length + $file.Length + $tail.Length)
    [Array]::Copy($head, 0, $body, 0, $head.Length)
    [Array]::Copy($file, 0, $body, $head.Length, $file.Length)
    [Array]::Copy($tail, 0, $body, $head.Length + $file.Length, $tail.Length)

    $headers = @{ Authorization = (Get-PowerBIAccessToken -AsString) }
    $baseUrl = "https://api.powerbi.com/v1.0/myorg/groups/$($script:Workspace.id)/imports"
    try {
        $import = Invoke-RestMethod -Method Post -Uri "$($baseUrl)?datasetDisplayName=$([uri]::EscapeDataString($name)).pbix&nameConflict=CreateOrOverwrite" `
            -Headers $headers -ContentType "multipart/form-data; boundary=$boundary" -Body $body
        do {
            Start-Sleep -Seconds 3
            $import = Invoke-RestMethod -Method Get -Uri "$baseUrl/$($import.id)" -Headers $headers
        } while ($import.importState -eq 'Publishing')
    } catch {
        $detail = if ($_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
        Write-Host "Publication refusée par Power BI : $detail" -ForegroundColor Red
        if ($detail -match 'PowerBINotLicensedException') {
            Write-Host @"
Votre compte n'a pas de licence Power BI Pro ou PPU (licence gratuite) : publication et Embed Tokens impossibles.
Activez l'essai gratuit (app.powerbi.com > photo de profil ou Paramètres > Gérer la licence personnelle > Démarrer l'essai),
ou demandez une licence Pro à votre administrateur, puis relancez le simulateur.
"@ -ForegroundColor Yellow
            throw 'Licence Power BI Pro ou PPU requise.'
        }
        Write-Host @"
Causes fréquentes :
  - licence Power BI gratuite : une licence Pro, PPU ou un essai est nécessaire (app.powerbi.com > Paramètres > Gérer la licence personnelle) ;
  - l'administrateur Power BI du tenant bloque l'import de fichiers ou la création d'espaces de travail.
Contournement : dans app.powerbi.com, espace « $WorkspaceName » > Importer > Rapport > À partir de cet ordinateur,
choisir $fullPath, puis relancer le simulateur (il réutilise un rapport déjà publié).
"@ -ForegroundColor Yellow
        throw
    }
    if ($import.importState -ne 'Succeeded') {
        throw "Import Power BI terminé avec l'état « $($import.importState) »."
    }
}

$script:Workspace = (Invoke-PowerBIRestMethod -Method Get -Url 'groups' | ConvertFrom-Json).value |
    Where-Object { $_.name -eq $WorkspaceName } | Select-Object -First 1
if (-not $script:Workspace) {
    Write-Host "Création de l'espace de travail « $WorkspaceName »..."
    $script:Workspace = Invoke-PowerBIRestMethod -Method Post -Url 'groups?workspaceV2=True' -Body (@{ name = $WorkspaceName } | ConvertTo-Json) | ConvertFrom-Json
}

if ($PbixPath) {
    Publish-Pbix $PbixPath
}
if (-not (Get-WorkspaceReports | Where-Object { $_.name -eq 'AdventureWorks Sales' })) {
    if (-not (Test-Path $SamplePbixPath)) {
        Write-Host "Téléchargement du rapport d'exemple Microsoft (8 Mo)..."
        New-Item -ItemType Directory -Force -Path (Split-Path $SamplePbixPath) | Out-Null
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = 'SilentlyContinue'
        Invoke-WebRequest -Uri $SamplePbixUrl -OutFile $SamplePbixPath -UseBasicParsing
    }
    Publish-Pbix $SamplePbixPath
}

# --- Réponses HTTP ------------------------------------------------------------------------------------------

function Write-Log([string] $Method, [string] $Path, [int] $Status, [string] $Detail) {
    $color = if ($Status -ge 400) { 'Yellow' } else { 'Gray' }
    Write-Host ('{0:HH:mm:ss}  {1,-7} {2,-13} {3}  {4}' -f (Get-Date), $Method, $Path, $Status, $Detail) -ForegroundColor $color
}

function Send-Json($Context, [int] $Status, $Body, [string] $Detail) {
    $response = $Context.Response
    $response.StatusCode = $Status
    $response.ContentType = 'application/json; charset=utf-8'
    $response.AddHeader('Cache-Control', 'no-store')
    $bytes = [System.Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $Body -Depth 5 -Compress))
    $response.ContentLength64 = $bytes.Length
    $response.OutputStream.Write($bytes, 0, $bytes.Length)
    $response.Close()
    Write-Log $Context.Request.HttpMethod $Context.Request.Url.AbsolutePath $Status $Detail
}

# Format d'erreur de l'exemple Microsoft : { status, error }. Le code n'apparaît que dans le journal.
function Send-Error($Context, [int] $Status, [string] $Code, [string] $Message) {
    Send-Json $Context $Status ([ordered]@{ status = $Status; error = $Message }) $Code
}

function Get-Catalog {
    $catalog = @(Get-WorkspaceReports | ForEach-Object { [ordered]@{ reportId = $_.id; reportName = $_.name } })
    if ($SimulateErrors) {
        $catalog += @($TestReports.Keys | ForEach-Object { [ordered]@{ reportId = $_; reportName = $TestReports[$_] } })
    }
    , $catalog
}

# Équivalent de getEmbedInfo() de l'exemple Microsoft (embedUrl du rapport + GenerateToken en lecture seule),
# renvoyé à plat comme le fera l'Azure Function : { reportId, reportName, embedUrl, embedToken, expiration }.
function New-EmbedResponse($Report) {
    $body = @{ accessLevel = 'View'; lifetimeInMinutes = $TokenLifetimeMinutes } | ConvertTo-Json
    $raw = Invoke-PowerBIRestMethod -Method Post -Url "groups/$($script:Workspace.id)/reports/$($Report.id)/GenerateToken" -Body $body
    # Extraction brute : ConvertFrom-Json (PowerShell 7) convertirait la date en heure locale sans fuseau.
    [ordered]@{
        reportId   = $Report.id
        reportName = $Report.name
        embedUrl   = $Report.embedUrl
        embedToken = [regex]::Match($raw, '"token"\s*:\s*"([^"]+)"').Groups[1].Value
        expiration = [regex]::Match($raw, '"expiration"\s*:\s*"([^"]+)"').Groups[1].Value
    }
}

function Invoke-Embed($Context) {
    $reportId = $Context.Request.QueryString['reportId']
    if (-not $reportId -or $reportId.Length -gt 200) {
        return Send-Error $Context 400 'INVALID_REQUEST' 'Paramètre reportId absent ou invalide'
    }

    $reports = @(Get-WorkspaceReports)
    $sample = $reports | Where-Object { $_.name -eq 'AdventureWorks Sales' } | Select-Object -First 1
    if ($SimulateErrors -and $TestReports.Contains($reportId)) {
        $CallCounts[$reportId] = 1 + [int]$CallCounts[$reportId]
        switch ($reportId) {
            'test-acces-refuse' { return Send-Error $Context 403 'REPORT_FORBIDDEN' "Utilisateur non autorisé sur ce rapport" }
            'test-rapport-supprime' { return Send-Error $Context 404 'REPORT_NOT_FOUND' 'Rapport supprimé dans Power BI' }
            'test-indisponible' { return Send-Error $Context 503 'SERVICE_UNAVAILABLE' 'Indisponibilité simulée' }
            'test-perte-droits' {
                if ($CallCounts[$reportId] -gt 1) {
                    return Send-Error $Context 403 'USER_FORBIDDEN' "Utilisateur retiré du groupe autorisé"
                }
                return Send-Json $Context 200 (New-EmbedResponse $sample) "jeton généré (AdventureWorks Sales, accès retiré au prochain appel)"
            }
        }
    }

    # Rapport fictif du portail : jeton du vrai rapport associé, renvoyé sous le nom fictif.
    $portalReport = $PortalReports | Where-Object { $_.id -eq $reportId } | Select-Object -First 1
    if ($portalReport) {
        $target = Get-PortalTarget $reports ([array]::IndexOf($PortalReports, $portalReport))
        $result = New-EmbedResponse $target
        $result.reportName = $portalReport.name
        return Send-Json $Context 200 $result "jeton généré ($($portalReport.name) -> $($target.name), expire $($result.expiration))"
    }

    # Contrôle côté serveur : le reportId du navigateur n'est accepté que s'il figure dans la liste autorisée.
    $report = $reports | Where-Object { $_.id -eq $reportId } | Select-Object -First 1
    if (-not $report) {
        return Send-Error $Context 404 'REPORT_NOT_FOUND' 'Rapport inconnu ou non autorisé'
    }
    $result = New-EmbedResponse $report
    Send-Json $Context 200 $result "jeton généré ($($report.name), expire $($result.expiration))"
}

# Vrai rapport affiché pour le rapport fictif n° $Index : répartition tournante sur les rapports de l'espace de travail.
function Get-PortalTarget($Reports, [int] $Index) {
    $real = @($Reports | Sort-Object name)
    $real[$Index % $real.Count]
}

# Équivalent de la future route GET /api/reports de l'Azure Function : rapports autorisés pour l'utilisateur.
function Invoke-Reports($Context) {
    $order = 0
    $list = @($PortalReports | ForEach-Object {
        $order++
        [ordered]@{ reportId = $_.id; reportName = $_.name; category = $_.category; order = $order }
    })
    if ($SimulateErrors) {
        $list += @($TestReports.Keys | ForEach-Object {
            $order++
            [ordered]@{ reportId = $_; reportName = $TestReports[$_]; category = 'Tests (erreurs simulées)'; order = $order }
        })
    }
    Send-Json $Context 200 ([ordered]@{ reports = $list }) "$($list.Count) rapports"
}

function Invoke-Request($Context) {
    $request = $Context.Request
    $origin = $request.Headers['Origin']
    if ($origin -and $origin -match $AllowedOrigin) {
        $Context.Response.AddHeader('Access-Control-Allow-Origin', $origin)
        $Context.Response.AddHeader('Vary', 'Origin')
        $Context.Response.AddHeader('Access-Control-Allow-Methods', 'GET, OPTIONS')
        $Context.Response.AddHeader('Access-Control-Allow-Headers', 'Authorization, Content-Type, Accept')
        $Context.Response.AddHeader('Access-Control-Allow-Private-Network', 'true')
    }

    # Requête préliminaire CORS : jamais d'authentification.
    if ($request.HttpMethod -eq 'OPTIONS') {
        $Context.Response.StatusCode = 204
        $Context.Response.Close()
        Write-Log 'OPTIONS' $request.Url.AbsolutePath 204 "préliminaire CORS ($origin)"
        return
    }
    if ($request.Headers['Authorization'] -notmatch '^Bearer\s+\S+') {
        return Send-Error $Context 401 'UNAUTHENTICATED' 'En-tête Authorization: Bearer absent'
    }

    switch ("$($request.HttpMethod) $($request.Url.AbsolutePath.TrimEnd('/'))") {
        'GET /api/getEmbedToken' { Invoke-Embed $Context }
        'GET /api/reports' { Invoke-Reports $Context }
        default { Send-Error $Context 404 'ROUTE_NOT_FOUND' 'Route inconnue' }
    }
}

# --- Boucle d'écoute ----------------------------------------------------------------------------------------

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()

Write-Host ''
Write-Host "Simulateur de l'API d'intégration à l'écoute sur http://localhost:$Port" -ForegroundColor Green
Write-Host "Espace de travail : $WorkspaceName ; durée des jetons : $TokenLifetimeMinutes min"
Write-Host 'Vrais rapports de l''espace de travail (affichés sous les noms fictifs du portail) :'
foreach ($item in (Get-Catalog)) { Write-Host "  $($item.reportId)   $($item.reportName)" -ForegroundColor Cyan }
Write-Host "Mode portail : $($PortalReports.Count) rapports fictifs sur GET /api/reports (3 thématiques), aucun ID à saisir."
Write-Host 'Workbench : propriétés de la WebPart > Mode simulation activé. Arrêt : Ctrl+C.'
Write-Host ''

try {
    while ($listener.IsListening) {
        $pending = $listener.GetContextAsync()
        # Attente par tranches pour que Ctrl+C reste opérant.
        while (-not $pending.Wait(500)) { }
        $context = $pending.Result
        try {
            Invoke-Request $context
        } catch {
            Write-Host "Erreur lors du traitement : $($_.Exception.Message)" -ForegroundColor Red
            try { Send-Error $context 500 'POWERBI_ERROR' 'Erreur lors de l''appel à Power BI' } catch { }
        }
    }
} finally {
    $listener.Stop()
    $listener.Close()
    Write-Host 'Simulateur arrêté.'
}
