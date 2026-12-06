# Repair the system PATH: puts back the Windows folders an installer removed, and saves PATH in the right
# format (so %SystemRoot% is filled in). Makes a backup first. Nothing else on the PC is changed.
# Start it with Repair_PATH.bat (it asks for administrator rights).
$ErrorActionPreference = "Stop"
$ToolDir = [string]$env:DOCTOR_DIR; if (-not $ToolDir) { $ToolDir = $PSScriptRoot }
$Hive = [Microsoft.Win32.Registry]::LocalMachine
$Sub = 'SYSTEM\CurrentControlSet\Control\Session Manager\Environment'
if ($env:REPAIR_TEST_KEY) { $Hive = [Microsoft.Win32.Registry]::CurrentUser; $Sub = $env:REPAIR_TEST_KEY }     # tests only
function Say([string]$t, [string]$c = "Gray") { Write-Host $t -ForegroundColor $c }
function Norm-Dir([string]$p) { return ([Environment]::ExpandEnvironmentVariables($p).Trim().Trim('"').TrimEnd('\')).ToLower() }
Say ""; Say "  Repair PATH - puts back the Windows folders in the system PATH" "Cyan"; Say ""

$key = $Hive.OpenSubKey($Sub, $true)
if (-not $key) { Say "  Cannot open the system settings - start Repair_PATH.bat and click 'Yes' for administrator rights." "Red"; exit 1 }
$raw = [string]$key.GetValue("Path", "", [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
$kind = "missing"; try { $kind = [string]$key.GetValueKind("Path") } catch { }
$need = @('%SystemRoot%\system32', '%SystemRoot%', '%SystemRoot%\System32\Wbem', '%SYSTEMROOT%\System32\WindowsPowerShell\v1.0\', '%SYSTEMROOT%\System32\OpenSSH\')
$entries = @($raw -split ';' | Where-Object { $_.Trim() })
$seen = @{}; $keep = New-Object System.Collections.Generic.List[string]; $dups = 0
foreach ($e in $entries) { $n = Norm-Dir $e; if ($seen.ContainsKey($n)) { $dups++ } else { $seen[$n] = $true; $keep.Add($e.Trim()) } }
$added = @()
foreach ($nd in $need) {
    $n = Norm-Dir $nd
    if (-not $seen.ContainsKey($n) -and (Test-Path -LiteralPath ([Environment]::ExpandEnvironmentVariables($nd)))) { $added += $nd; $seen[$n] = $true }
}
$new = (@($added) + @($keep)) -join ';'
$comspec = [string]$key.GetValue("ComSpec", "", [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
$fixCom = (-not $comspec) -or -not (Test-Path -LiteralPath ([Environment]::ExpandEnvironmentVariables($comspec)))
if ($added.Count -eq 0 -and $kind -eq "ExpandString" -and $dups -eq 0 -and $raw -notmatch ';;' -and -not $fixCom) {
    Say "  The system PATH is fine - nothing was changed." "Green"; exit 0
}
# backup first
$stamp = (Get-Date).ToString("yyyy-MM-dd_HHmmss")
$bk = Join-Path $ToolDir ("PATH_backup_" + $env:COMPUTERNAME + "_" + $stamp + ".txt")
$bkText = "System PATH before Repair_PATH (" + $stamp + "), type " + $kind + ":`r`n" + $raw + "`r`n`r`nComSpec: " + $comspec + "`r`n"
try { [IO.File]::WriteAllText($bk, $bkText) } catch { $bk = Join-Path $env:TEMP (Split-Path $bk -Leaf); [IO.File]::WriteAllText($bk, $bkText) }
Say ("  Backup of the old PATH: " + $bk) "Gray"
$key.SetValue("Path", $new, [Microsoft.Win32.RegistryValueKind]::ExpandString)
foreach ($a in $added) { Say ("  added      " + $a) "Green" }
if ($kind -ne "ExpandString") { Say ("  fixed      PATH type (was " + $kind + ", now ExpandString - %SystemRoot% is filled in again)") "Green" }
if ($dups) { Say ("  removed    " + $dups + " duplicate entr" + @("y", "ies")[[int]($dups -gt 1)]) "Green" }
if ($raw -match ';;') { Say "  removed    empty entries" "Green" }
if ($fixCom) { $key.SetValue("ComSpec", '%SystemRoot%\system32\cmd.exe', [Microsoft.Win32.RegistryValueKind]::ExpandString); Say "  fixed      ComSpec (the Command Prompt setting)" "Green" }
$key.Close()
# tell Windows the settings changed
try {
    Add-Type -Namespace RepairPath -Name W -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern System.IntPtr SendMessageTimeout(System.IntPtr h, uint m, System.UIntPtr w, string l, uint f, uint t, out System.UIntPtr r);'
    $res = [UIntPtr]::Zero; [void][RepairPath.W]::SendMessageTimeout([IntPtr]0xffff, 0x1A, [UIntPtr]::Zero, "Environment", 2, 5000, [ref]$res)
} catch { }
Say ""; Say "  Done. RESTART the laptop, then start the exam again (Start_Exam.bat)." "Cyan"
exit 0
