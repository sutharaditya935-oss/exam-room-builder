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

Remove-Item -LiteralPath $Out -Recurse -Force -ErrorAction SilentlyContinue
Write-Output ("RESULT: " + $script:pass + " passed, " + $script:fail + " failed")
if ($script:fail -gt 0) { exit 1 }
exit 0
