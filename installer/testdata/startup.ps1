$ErrorActionPreference = 'Stop'
$source = Get-Content installer/Install-ResearchTools.ps1 -Raw
$start = $source.IndexOf('function Test-OldLauncher')
. ([scriptblock]::Create($source.Substring($start,$source.IndexOf('function Remove-LegacyLocalMcpServices')-$start)))
function Log($Message) { Write-Host $Message }
function Export-ScheduledTask($InputObject) { '<Task />' }
function Unregister-ScheduledTask($InputObject,$Confirm) { $script:removed += $InputObject.TaskName }
$removed = @()
$id = [guid]::NewGuid().ToString()
$root = Join-Path $env:RUNNER_TEMP "Research Tools $id"
$Backup = Join-Path $root 'Backup'
$startup = Join-Path $root 'Startup'
$key = "HKCU:\Software\ResearchToolsTest-$id"
$paths = @("$root\ResearchTools-Launcher.vbs","$root\DuckAI\ResearchTools-Launcher.vbs")
$provider = "$root\ResearchTools-DuckAI-Provider.vbs"
$exe = "$env:WINDIR\System32\wscript.exe"
try {
    New-Item -ItemType Directory -Path $startup,$Backup -Force | Out-Null
    New-Item -Path $key -Force | Out-Null
    $shell = New-Object -ComObject WScript.Shell
    foreach ($n in 0,1,2) {
        $target = @($paths[0],$paths[1],$provider)[$n]
        New-ItemProperty -Path $key -Name "Run$n" -Value ('wscript.exe //B "' + $target + '"') | Out-Null
        $link = $shell.CreateShortcut("$startup\Test$n.lnk")
        $link.TargetPath = $exe
        $link.Arguments = '"' + $target + '"'
        $link.Save()
    }
    $tasks = foreach ($n in 0,1,2,3) {
        $target = @($paths[0],$paths[1],$provider,$paths[0])[$n]
        $actions = @([pscustomobject]@{Execute=$exe;Arguments=('"'+$target+'"')})
        if ($n -eq 3) { $actions += [pscustomobject]@{Execute='other.exe';Arguments=''} }
        [pscustomobject]@{Principal=@{UserId=$env:USERNAME};TaskName="Old$n";TaskPath='\';Actions=$actions}
    }
    Remove-OldStartup $paths $startup @($key) $tasks
    Remove-OldStartup $paths $startup @($key) @()
    if (($removed -join ',') -ne 'Old0,Old1') { throw 'Incorrect task cleanup' }
    if (((Get-Item $key).GetValueNames() -join ',') -ne 'Run2') { throw 'Incorrect Run cleanup' }
    if (((Get-ChildItem $startup).Name -join ',') -ne 'Test2.lnk') { throw 'Incorrect shortcut cleanup' }
    if (@(Get-ChildItem $Backup -Recurse -File).Count -ne 6) { throw 'Backup missing' }
    if (Test-OldLauncher ('other.exe "' + $paths[0] + '"') $paths) { throw 'Unrelated program matched' }
} finally {
    Remove-Item -LiteralPath $key,$root -Recurse -Force -ErrorAction SilentlyContinue
}
