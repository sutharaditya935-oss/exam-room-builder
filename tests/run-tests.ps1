# Automated tests for Exam Room Builder (no window, no keyboard).
# Run:  powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1
# Used by GitHub Actions on Windows Server 2022 (Windows 10 generation) and 2025 (Windows 11 generation).
# Exit code 0 = all passed. Microsoft Word is optional: without it the PDF check is skipped.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Out  = Join-Path ([System.IO.Path]::GetTempPath()) ("examroom-tests-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $Out | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$script:pass = 0; $script:fail = 0
function Check([string]$name, [bool]$ok, [string]$detail = "") {
    if ($ok) { $script:pass++; Write-Output ("  PASS  " + $name) }
    else { $script:fail++; Write-Output ("  FAIL  " + $name + "   <<< " + $detail) }
}
Write-Output ("Windows " + [Environment]::OSVersion.Version + ", PowerShell " + $PSVersionTable.PSVersion + ", .NET release " + (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full").Release)

# ---------- the scripts ----------
foreach ($f in "ExamBuilder.ps1", "RoomTemplate\ExamRoom.ps1") {
    $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Root $f), [ref]$null, [ref]$e)
    Check "$f parses" (-not $e) ([string]($e | Select-Object -First 1))
}

# ---------- load the app's code (functions + constants), without opening its window ----------
$AppName = "Exam Room Builder"; $AppDir = $Root; $TemplatePath = Join-Path $Root "RoomTemplate\ExamRoom.ps1"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
Add-Type -TypeDefinition 'namespace ExamRoom { public class TestCase { public string Input { get; set; } public string Expected { get; set; } public TestCase() { Input = ""; Expected = ""; } } }'
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Root "ExamBuilder.ps1"), [ref]$null, [ref]$null)
foreach ($v in 'TypeCodes', 'TypeNames', 'BloomLevels', 'BloomCodes', 'CSFont', 'DocxParts') {
    . ([scriptblock]::Create(($ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$' + $v) }, $true)).Extent.Text))
}
foreach ($f in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { if ($f.Name -ne 'Show-Msg') { . ([scriptblock]::Create($f.Extent.Text)) } }

# ---------- sample exam ----------
$script:Exam = Import-Project (Join-Path $Root "Samples\ComputerNetworks_Sample.exam.json")
Check "sample opens with labels Q.1(a), Q.1(b), Q.2" (((Get-QLabels) -join ",") -eq "Q.1(a),Q.1(b),Q.2") ((Get-QLabels) -join ",")
Check "sample has no question-paper problems" ((Get-PaperProblems).Count -eq 0) ((Get-PaperProblems) -join "; ")
Check "CO marks CO1=10 CO2=10" (((Get-COMarks)[0..1] -join ",") -eq "10,10") ((Get-COMarks) -join ",")
Check "Bloom marks R5 U5 A10" (((Get-BloomMarks) -join ",") -eq "5,5,10,0,0,0") ((Get-BloomMarks) -join ",")

# ---------- question paper ----------
$word = $false; try { $w = New-Object -ComObject Word.Application; $w.Quit(); $word = $true } catch { }
$res = Write-QuestionPapers (Join-Path $Out "papers") $word
foreach ($d in @($res.Files | Where-Object { $_ -like "*.docx" })) {
    $z = [System.IO.Compression.ZipFile]::OpenRead($d)
    $sr = New-Object System.IO.StreamReader($z.GetEntry("word/document.xml").Open()); $xmlText = $sr.ReadToEnd(); $sr.Close(); $z.Dispose()
    $ok = $true; try { [void]([xml]$xmlText) } catch { $ok = $false }
    Check ("valid Word document: " + (Split-Path $d -Leaf)) ($ok -and $xmlText -match "Total Marks: 20")
}
if ($word) { Check "PDF papers made by Word" (@($res.Files | Where-Object { $_ -like "*.pdf" -and (Test-Path -LiteralPath $_) }).Count -eq 2 -and -not $res.PdfError) $res.PdfError }
else { Write-Output "  SKIP  PDF papers (Microsoft Word is not installed here)" }

# ---------- validation ----------
$keep = $script:Exam.ExamName; $script:Exam.ExamName = ""
Check "validation: empty Examination is reported" (@(Get-PaperProblems | Where-Object { $_ -like "Examination*" }).Count -eq 1)
$script:Exam.ExamName = $keep
$script:Exam.PasswordHash = ""
Check "validation: missing password stops the exam room" (@(Get-ExamProblems | Where-Object { $_ -like "No faculty password*" }).Count -eq 1)
$script:Exam.PasswordHash = Get-Sha256 "demo@1234"

# ---------- password protection (PBKDF2-HMAC-SHA256, works on .NET 4.5+) ----------
[void](Get-PasswordKeys "x" (New-Object byte[] 16))
function Hex($b) { ($b | ForEach-Object { $_.ToString("x2") }) -join "" }
$pb = [Text.Encoding]::UTF8.GetBytes("password"); $sb = [Text.Encoding]::UTF8.GetBytes("salt")
Check "PBKDF2-SHA256 official test vector (1 round)" ((Hex ([ExamRoom.Kdf]::Pbkdf2Sha256($pb, $sb, 1, 32))) -eq "120fb6cffcf8b32c43e7225256c4f837a86548c92ccc35480805987cb70be17b")
Check "PBKDF2-SHA256 official test vector (4096 rounds)" ((Hex ([ExamRoom.Kdf]::Pbkdf2Sha256($pb, $sb, 4096, 32))) -eq "c5e478d59288c841aa530db6845c4c8d962893a001ce4e11a4963873aa98134a")
$prot = Protect-WithPassword "secret" "demo@1234"
Check "protected data opens with the right password" ((Unprotect-WithPassword $prot "demo@1234") -eq "secret")
Check "...and not with a wrong one" ($null -eq (Unprotect-WithPassword $prot "wrong-pass"))

# ---------- exam room ----------
New-ExamKeyPair "demo@1234"
Check "exam has no room problems" ((Get-ExamProblems).Count -eq 0) ((Get-ExamProblems) -join "; ")
$sd = Join-Path $Out "room\T_StudentRoom"
[void](Build-ExamRoomFiles $sd "$sd.zip" (Join-Path $Out "room\T_FacultyTools") "T")
$ej = [IO.File]::ReadAllText((Join-Path $sd "exam.json"))
Check "student room generated (script, exam, launcher, zip)" ((Test-Path "$sd\ExamRoom.ps1") -and (Test-Path "$sd\Start_Exam.bat") -and (Test-Path "$sd.zip"))
Check "student copy has NO test cases" (-not ($ej -match '"Tests"|"Expected"'))
Check "student copy has ONLY the public key" ((ConvertFrom-Json $ej).SubmissionKey -like "<RSAKeyValue><Modulus>*" -and (ConvertFrom-Json $ej).SubmissionKey -notlike "*<D>*")

# ---------- sealed submission: the ROOM's own sealing code -> the APP opens it ----------
$rast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Root "RoomTemplate\ExamRoom.ps1"), [ref]$null, [ref]$null)
. ([scriptblock]::Create(($rast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Protect-Package' }, $true)).Extent.Text))
$SubmissionKey = $script:Exam.KeyPublic
$payload = [Text.Encoding]::UTF8.GetBytes("pretend submission zip")
$sealed = Protect-Package $payload ([ordered]@{ Enroll = "T001"; Name = "Test" })
$sp = Join-Path $Out "T001_TEST.examsub"; [IO.File]::WriteAllBytes($sp, $sealed)
Check "sealed file does not contain the answer text" (-not ([Text.Encoding]::UTF8.GetString($sealed)).Contains("pretend submission"))
$rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider; $rsa.PersistKeyInCsp = $false
$rsa.FromXmlString((Unprotect-WithPassword $script:Exam.KeyPrivate "demo@1234"))
$u = Unprotect-Package $sp $rsa
Check "the faculty app opens the sealed file" ($u.Ok -and [Text.Encoding]::UTF8.GetString($u.ZipBytes) -eq "pretend submission zip") $u.Error
$sealed[$sealed.Length - 40] = $sealed[$sealed.Length - 40] -bxor 0xFF; [IO.File]::WriteAllBytes($sp, $sealed)
Check "a changed (tampered) sealed file is detected" ((Unprotect-Package $sp $rsa).Error -like "TAMPERED*")

# ---------- the exam room on THIS Windows version (runs on the Windows 10 and Windows 11 generation) ----------
# every piece of Windows helper code the room compiles (console colours, Ctrl+C guard, window lock, focus watcher, program runner)
$addTypes = @($rast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq "Add-Type" -and ($n.Extent.Text -match "-TypeDefinition|-MemberDefinition") }, $true))
$compiled = 0; $cerr = ""
foreach ($c in $addTypes) {
    $txt = $c.Extent.Text -replace '-ErrorAction\s+\w+', ''
    $txt = [regex]::Replace($txt, '-Name\s+(\w+)\s+-Namespace\s+(\w+)', { param($m) "-Name " + $m.Groups[1].Value + " -Namespace CiTest" + $m.Groups[2].Value })
    $txt = $txt -replace 'namespace (ExamVT|ExamRun) \{', 'namespace CiTest$1 {'
    try { . ([scriptblock]::Create($txt + " -ErrorAction Stop")); $compiled++ } catch { $cerr += $_.Exception.Message + " | " }
}
Check ("the room's Windows helper code compiles here (" + $compiled + " of " + $addTypes.Count + " parts)") ($compiled -eq $addTypes.Count -and $compiled -ge 5) $cerr
# the code check (programs that cheat are not run, honest ones are)
. ([scriptblock]::Create(($rast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq "Get-BlockedReason" }, $true)).Extent.Text))
$scanFile = Join-Path $Out "scan.c"; function AnswerPath($q) { return $scanFile }
[IO.File]::WriteAllText($scanFile, "#include <stdlib.h>`nint main(){ system(""type notes.txt""); }")
$b1 = Get-BlockedReason ([pscustomobject]@{ Type = "c"; Label = "Q" })
[IO.File]::WriteAllText($scanFile, "#include <stdio.h>`nint main(){ int a,b; scanf(""%d %d"",&a,&b); printf(""%d\n"",a+b); return 0; }")
$b2 = Get-BlockedReason ([pscustomobject]@{ Type = "c"; Label = "Q" })
Check "a program that runs commands is not run; an honest one is" ([bool]$b1 -and -not $b2) ("cheat: '" + $b1 + "' honest: '" + $b2 + "'")
# the PC's lock record (registry, current user)
$rk = "HKCU:\Software\ExamRoomBuilder\Sessions\citest" + [guid]::NewGuid().ToString("N").Substring(0, 8)
try { New-Item -Path $rk -Force | Out-Null; Set-ItemProperty -LiteralPath $rk -Name Locked -Value "x"; $okReg = ((Get-ItemProperty -LiteralPath $rk).Locked -eq "x") } catch { $okReg = $false }
Remove-Item -LiteralPath $rk -Recurse -Force -ErrorAction SilentlyContinue
Check "the PC remembers a lock (registry record works)" $okReg
# the classic console window can host the room (Start_Exam.bat uses conhost.exe)
$bat = [IO.File]::ReadAllText((Join-Path $sd "Start_Exam.bat"))
Check "Start_Exam.bat opens the classic console, with a fallback" ($bat -match 'conhost\.exe' -and $bat -match ':plain')
$flag = Join-Path $Out "conhost_ok.txt"
$conhost = Join-Path $env:SystemRoot "System32\conhost.exe"
if (Test-Path $conhost) {
    Start-Process $conhost -ArgumentList ("powershell -NoProfile -ExecutionPolicy Bypass -Command ""Set-Content -LiteralPath '" + $flag + "' -Value ok""") | Out-Null
    for ($i = 0; $i -lt 60 -and -not (Test-Path $flag); $i++) { Start-Sleep -Milliseconds 500 }
}
Check "conhost.exe exists and runs PowerShell in a classic console" (Test-Path $flag) $conhost
# a generated room really STARTS (through its Start_Exam.bat) and waits at the sign-in screen without errors
$rdir = Join-Path $Out "room_start"; Copy-Item $sd $rdir -Recurse
$before = @(Get-Process powershell -ErrorAction SilentlyContinue | ForEach-Object Id)
Start-Process "cmd.exe" -ArgumentList ("/c """ + (Join-Path $rdir "Start_Exam.bat") + """") -WorkingDirectory $rdir -WindowStyle Hidden | Out-Null
$roomProc = $null
for ($i = 0; $i -lt 60 -and -not $roomProc; $i++) {
    Start-Sleep -Milliseconds 500
    $roomProc = Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $before -notcontains $_.ProcessId -and $_.CommandLine -like ("*" + $rdir + "*") } | Select-Object -First 1
}
Start-Sleep 6
$alive = $roomProc -and [bool](Get-Process -Id $roomProc.ProcessId -ErrorAction SilentlyContinue)
$ready = Test-Path (Join-Path $rdir "Room_Data\answers")
$errs = Test-Path (Join-Path $rdir "Room_Data\room_errors.log")
Check "a generated exam room starts on this Windows version and waits for the student" ($alive -and $ready -and -not $errs) ("started: " + [bool]$roomProc + ", still running: " + $alive + ", answers folder: " + $ready + ", errors: " + $errs)
if ($roomProc) { Stop-Process -Id $roomProc.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep 1

Remove-Item -LiteralPath $Out -Recurse -Force -ErrorAction SilentlyContinue
Write-Output ("RESULT: " + $script:pass + " passed, " + $script:fail + " failed")
if ($script:fail -gt 0) { exit 1 }
exit 0
