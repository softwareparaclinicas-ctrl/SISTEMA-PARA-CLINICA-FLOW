param(
  [string]$ComposeFile = "docker-compose.mysql.yml",
  [string]$DbService   = "db",
  [string]$Database    = "clinica",
  [string]$User        = "root",
  [string]$Password    = "root",
  [string]$OutDir      = "backups"
)

$ErrorActionPreference = "Stop"

# pasta backups\
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

# timestamp seguro pra nome de arquivo
$ts = Get-Date -Format "yyyyMMdd_HHmmss"
$outFile = Join-Path $OutDir "backup_${Database}_$ts.sql"

# dump (sem warning de senha na linha, usando MYSQL_PWD dentro do container)
docker compose -f $ComposeFile exec -T $DbService bash -lc "export MYSQL_PWD=$Password; mysqldump -u$User --databases $Database --single-transaction --routines --triggers" `
  | Out-File -FilePath $outFile -Encoding ascii

Write-Host "✅ Backup gerado: $outFile"