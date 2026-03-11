param(
  [Parameter(Mandatory=$true)]
  [string]$File,

  [string]$ComposeFile = "docker-compose.mysql.yml",
  [string]$DbService   = "db",
  [string]$User        = "root",
  [string]$Password    = "root",
  [string]$BackupDir   = "backups"
)

# Encoding (pra não aparecer âœ… etc)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$ErrorActionPreference = "Stop"

function Resolve-BackupFile([string]$fileArg) {
  if ([string]::IsNullOrWhiteSpace($fileArg)) {
    throw "Parâmetro -File está vazio."
  }

  if ($fileArg -ieq "latest") {
    $latest = Get-ChildItem -Path $BackupDir -Filter "*.sql" |
      Sort-Object LastWriteTime -Descending |
      Select-Object -First 1
    if (!$latest) { throw "Nenhum .sql encontrado em $BackupDir" }
    return $latest.FullName
  }

  if (Test-Path $fileArg) { return (Resolve-Path $fileArg).Path }

  $match = Get-ChildItem -Path $BackupDir -Filter "*.sql" |
    Where-Object { $_.Name -like "*$fileArg*" } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

  if ($match) { return $match.FullName }

  throw "Arquivo não encontrado: $fileArg (nem no diretório '$BackupDir')."
}

$resolved = Resolve-BackupFile $File

Write-Host "➡️  Restaurando: $resolved"

# Stream do SQL do Windows -> container
cmd /c "type ""$resolved"" | docker compose -f ""$ComposeFile"" exec -T ""$DbService"" bash -lc ""export MYSQL_PWD=$Password; mysql -u$User"""

Write-Host "✅ Restore aplicado: $resolved"