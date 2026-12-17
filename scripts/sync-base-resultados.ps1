param(
    [string]$SourcePath = "X:\SERVER_ANTIGO\SETOR DE COBRAN$([char]199)A\BASE DE DADOS\RESULTADOS ANUAIS\NOVA BASE RESULTADOS 2026.xlsm",
    [string]$DestPath = (Join-Path (Resolve-Path "$PSScriptRoot\..").Path "NOVA BASE RESULTADOS 2026.xlsm"),
    [string]$LogFile = "",
    [switch]$Quiet
)

$ErrorActionPreference = "Stop"

function Write-SyncLog {
    param([string]$Message)
    $stamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$stamp] [sync] $Message"
    if (-not $Quiet) { Write-Host $line }
    if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
        Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
    }
}

function Test-SourceStable {
    param([string]$Path, [int]$StableChecks = 3, [int]$DelaySeconds = 1)
    $lastLength = -1
    $lastWrite = $null
    $stable = 0
    $deadline = (Get-Date).AddMinutes(2)
    while ($stable -lt $StableChecks) {
        if ((Get-Date) -gt $deadline) { return $false }
        if (-not (Test-Path -LiteralPath $Path)) { return $false }
        $item = Get-Item -LiteralPath $Path
        $sameState = ($item.Length -eq $lastLength) -and ($item.LastWriteTimeUtc -eq $lastWrite)
        $canRead = $false
        try {
            $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            $stream.Close()
            $canRead = $true
        } catch { $canRead = $false }
        if ($sameState -and $canRead) { $stable += 1 }
        else { $stable = 0; $lastLength = $item.Length; $lastWrite = $item.LastWriteTimeUtc }
        Start-Sleep -Seconds $DelaySeconds
    }
    return $true
}

if (-not (Test-Path -LiteralPath $SourcePath)) {
    Write-SyncLog "Origem indisponivel: $SourcePath"
    exit 0
}

$sourceItem = Get-Item -LiteralPath $SourcePath
$destExists = Test-Path -LiteralPath $DestPath

if ($destExists) {
    $destItem = Get-Item -LiteralPath $DestPath
    if ($sourceItem.Length -eq $destItem.Length -and $sourceItem.LastWriteTimeUtc -eq $destItem.LastWriteTimeUtc) {
        # Nada mudou; sai silencioso.
        exit 0
    }
    if ($sourceItem.LastWriteTimeUtc -lt $destItem.LastWriteTimeUtc) {
        Write-SyncLog "Origem mais antiga que o destino; ignorando (origem=$($sourceItem.LastWriteTimeUtc) destino=$($destItem.LastWriteTimeUtc))."
        exit 0
    }
}

if (-not (Test-SourceStable -Path $SourcePath)) {
    Write-SyncLog "Arquivo de origem instavel (em gravacao). Nova tentativa no proximo ciclo."
    exit 0
}

$destDir = Split-Path -Parent -LiteralPath $DestPath
if (-not (Test-Path -LiteralPath $destDir)) {
    New-Item -ItemType Directory -Path $destDir | Out-Null
}

$tempDest = "$DestPath.synctmp"
try {
    Copy-Item -LiteralPath $SourcePath -Destination $tempDest -Force
    # Preserva o LastWriteTime para comparacoes futuras.
    (Get-Item -LiteralPath $tempDest).LastWriteTimeUtc = $sourceItem.LastWriteTimeUtc
    Move-Item -LiteralPath $tempDest -Destination $DestPath -Force
    Write-SyncLog "Planilha sincronizada da origem (LastWriteUtc=$($sourceItem.LastWriteTimeUtc), $($sourceItem.Length) bytes)."
}
catch {
    if (Test-Path -LiteralPath $tempDest) { Remove-Item -LiteralPath $tempDest -Force -ErrorAction SilentlyContinue }
    Write-SyncLog "Falha ao copiar da origem: $($_.Exception.Message)"
    exit 1
}
