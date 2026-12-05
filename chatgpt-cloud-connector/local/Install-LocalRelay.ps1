$ErrorActionPreference = 'Stop'
$node = (Get-Command node.exe -ErrorAction Stop).Source
& $node -e "require('node:sqlite')" 
if ($LASTEXITCODE -ne 0) { throw 'Install Node.js 22.13 or newer first.' }
$dir = Join-Path $env:LOCALAPPDATA 'ResearchTools\ChatGPTRelay'
New-Item -ItemType Directory -Force $dir | Out-Null
New-Item -ItemType Directory -Force (Join-Path $dir 'local'),(Join-Path $dir 'cloudflare') | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'server.mjs') (Join-Path $dir 'local\server.mjs') -Force
Copy-Item (Join-Path $PSScriptRoot '..\cloudflare\chatgpt-handoff-worker.js'),(Join-Path $PSScriptRoot '..\cloudflare\schema.sql'),(Join-Path $PSScriptRoot '..\cloudflare\package.json') (Join-Path $dir 'cloudflare') -Force
$launcher = Join-Path $dir 'Start-Relay.vbs'
$script = 'CreateObject("WScript.Shell").Run """' + $node + '"" ""' + (Join-Path $dir 'local\server.mjs') + '""", 0, False'
Set-Content -Path $launcher -Value $script -Encoding Unicode
$startup = [Environment]::GetFolderPath('Startup')
Copy-Item $launcher (Join-Path $startup 'ResearchTools-ChatGPTRelay.vbs') -Force
Start-Process wscript.exe -ArgumentList ('"' + $launcher + '"') 
Write-Host 'Relay: http://127.0.0.1:18083'
Write-Host "Token file: $dir\relay-token.txt"
