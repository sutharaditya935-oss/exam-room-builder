# launch.ps1  (STUDENT SIDE - plaintext, no secrets)
# Prompts for the exam code, verifies + decrypts room.sealed, writes the real exam.json + ExamRoom.ps1
# into a fresh temp run folder, and starts the exam maximized. A wrong code or an edited room.sealed
# fails the authentication check and the exam does not start.
$ErrorActionPreference = 'Stop'
#__SEALCORE_BOOTSTRAP__

$sealedFile = Join-Path $PSScriptRoot 'room.sealed'
if (-not (Test-Path -LiteralPath $sealedFile)) { Write-Host "  room.sealed is missing."; Read-Host "  Press Enter"; exit 1 }
$sealed = Get-Content -LiteralPath $sealedFile -Raw | ConvertFrom-Json

for ($try = 1; $try -le 5; $try++) {
    $code = Read-Host "  Enter the exam code"
    $plain = Unprotect-Sealed $sealed $code
    if ($null -ne $plain) { break }
    Write-Host "  Wrong code, or the exam files were changed on this PC. The exam cannot start."
    if ($try -eq 5) { Read-Host "  Too many attempts. Press Enter to close"; exit 1 }
}

$payload = [System.Text.Encoding]::UTF8.GetString($plain) | ConvertFrom-Json
$run = Join-Path $env:TEMP ("exam_" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $run | Out-Null
[System.IO.File]::WriteAllBytes((Join-Path $run 'exam.json'),    [Convert]::FromBase64String($payload.examjson))
[System.IO.File]::WriteAllBytes((Join-Path $run 'ExamRoom.ps1'), [Convert]::FromBase64String($payload.roomps1))

$ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
if (-not (Test-Path $ps)) { $ps = 'powershell' }
$conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
# Pass the room script as a BARE filename and set -WorkingDirectory to the run folder. Start-Process does not
# quote array args, so a full path under %TEMP% with a space in it (e.g. a 'C:\Users\First Last\...' profile)
# would be split and powershell would get a truncated -File path. A bare 'ExamRoom.ps1' resolved from the
# working directory has no space and sidesteps that entirely.
if (Test-Path $conhost) {
    Start-Process -FilePath $conhost -ArgumentList @($ps,'-ExecutionPolicy','Bypass','-NoProfile','-STA','-File','ExamRoom.ps1') -WorkingDirectory $run -WindowStyle Maximized -Wait
} else {
    Start-Process -FilePath $ps -ArgumentList @('-ExecutionPolicy','Bypass','-NoProfile','-STA','-File','ExamRoom.ps1') -WorkingDirectory $run -WindowStyle Maximized -Wait
}

# bring the finished submission(s) back next to this launcher. Search RECURSIVELY: a FINAL submit
# leaves the .examsub at the top of the run folder, but a LOCK/violation packs a PARTIAL submission
# (the student's saved answers so far) INSIDE Room_Data\. Without -Recurse that partial would be
# deleted with the run folder below - losing a locked student's work, which the lock screen promised
# was "saved and packed for the faculty".
$copyFailed = $false
Get-ChildItem -LiteralPath $run -Filter '*.examsub' -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
    $dest = Join-Path $PSScriptRoot $_.Name
    try {
        Copy-Item -LiteralPath $_.FullName -Destination $dest -Force -ErrorAction Stop
        if (-not (Test-Path -LiteralPath $dest)) { throw "destination not found after copy" }
        Write-Host ("  Submission saved next to Start_Exam.bat:  " + $_.Name)
    } catch {
        $copyFailed = $true
        Write-Host ("  WARNING: could not copy out " + $_.Name + " - it is kept in the exam data folder for recovery.") -ForegroundColor Yellow
    }
}
# keep the student's receipt too (a final submit writes it at the top of the run folder)
Get-ChildItem -LiteralPath $run -Filter 'HAND_THIS_FILE_TO_YOUR_FACULTY.txt' -Recurse -ErrorAction SilentlyContinue |
    Select-Object -First 1 | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $PSScriptRoot $_.Name) -Force -ErrorAction SilentlyContinue }

# Did a FINAL submit / faculty collect happen? Destroy-Room removes exam.json from the run folder;
# a lock or quit leaves it in place (so the faculty can still unlock). Only then do we self-destruct.
$finalDone = -not (Test-Path -LiteralPath (Join-Path $run 'exam.json'))
# NEVER delete the run folder (or self-destruct the sealed folder) if a submission could NOT be copied out:
# the run folder still holds the only .examsub, so deleting it would lose the student's submission.
if ($copyFailed) {
    Write-Host ("  Your exam data was kept at: " + $run) -ForegroundColor Yellow
    Write-Host "  Tell your invigilator - do NOT close this until the submission is recovered." -ForegroundColor Yellow
    $finalDone = $false
} else {
    Remove-Item -LiteralPath $run -Recurse -Force -ErrorAction SilentlyContinue
}

if ($finalDone) {
    # mirror the room's self-destruct on the SEALED folder: remove everything except the .examsub.
    # Do it from a detached helper so this launcher and Start_Exam.bat can exit first (files in use).
    $cleanupPs1 = Join-Path $env:TEMP ("examcleanup_" + [Guid]::NewGuid().ToString('N') + ".ps1")
    $dirLit = "'" + $PSScriptRoot.Replace("'", "''") + "'"
    $nl = "`r`n"
    $content = '$d = ' + $dirLit + $nl +
               "foreach (`$i in 0..29) {" + $nl +
               "  `$left = `$false" + $nl +
               "  foreach (`$f in 'room.sealed','launch.ps1','Start_Exam.bat','STUDENT_INSTRUCTIONS.txt','Repair_PATH.bat','Repair_PATH.ps1') { `$p = Join-Path `$d `$f; if (Test-Path -LiteralPath `$p) { Remove-Item -LiteralPath `$p -Force -ErrorAction SilentlyContinue; if (Test-Path -LiteralPath `$p) { `$left = `$true } } }" + $nl +
               "  if (-not `$left) { break }" + $nl +
               "  Start-Sleep -Milliseconds 150" + $nl +
               "}" + $nl +
               'Remove-Item -LiteralPath $MyInvocation.MyCommand.Path -Force -ErrorAction SilentlyContinue' + $nl
    [System.IO.File]::WriteAllText($cleanupPs1, $content, (New-Object System.Text.UTF8Encoding($false)))
    Start-Process -WindowStyle Hidden -FilePath $ps -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',$cleanupPs1)
    Write-Host "  Final submission complete. The exam room is removing itself; only your .examsub remains."
} else {
    Write-Host "  Exam closed without a final submit (locked or quit). The room is kept so faculty can unlock it."
}
Write-Host "  You can close this window."
Start-Sleep -Seconds 2
