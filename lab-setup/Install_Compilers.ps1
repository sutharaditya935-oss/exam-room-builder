param([switch]$Check, [switch]$Verify, [switch]$Force)
# Offline setup of a lab PC for Exam Room Builder: Python 3.13, Java JDK 21 (Eclipse Temurin), GCC/G++ (WinLibs), SQLite.
# Run "Install_Compilers.bat" (it asks for administrator rights). No internet needed.
# What is already installed and usable is SKIPPED (its version is shown); only what is missing is installed.
#   -Check  : change nothing - only verify the installers and test the C/C++ compiler from a temporary folder.
#   -Verify : change nothing - only show whether py, javac, java, gcc, g++ and sqlite3 are installed and working.
#   -Force  : install everything even if it is already there.
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$inst = Join-Path $here "installers"
$files = [ordered]@{
    Python = @{ File = "python-3.13.17-amd64.exe"; Sha = "5DA012101BA2E17113A9A1CD901E9CE1441086F2B7ECB5DE06EC94163899A190" }
    Java   = @{ File = "OpenJDK21U-jdk_x64_windows_hotspot_21.0.13.1_2.msi"; Sha = "24742E4539F122F0427E33B195C96C93A5369DA1F5DA95F642825CE3813FF815" }
    GCC    = @{ File = "winlibs-x86_64-posix-seh-gcc-16.2.0-mingw-w64ucrt-14.0.0-r3.zip"; Sha = "3C69305081E4A647144339A936244FCF7D3D9E558319E1AD7BE2CD2886D4B6A1" }
    SQLite = @{ File = "sqlite-tools-win-x64-3540100.zip"; Sha = "FB20997ADE5583A5FBF1E36DB7BC3C82C9416B3F314F16961E1572AA4E49487D" }
}
function Say([string]$t, [string]$c = "Gray") { Write-Host $t -ForegroundColor $c }
$bad = 0
Say ""; Say "  Exam Room Builder - lab PC setup (Python, Java JDK, GCC/G++, SQLite)" "Cyan"; Say ""

# What a NEW window will find. Versions are read through cmd: some tools (java -version) print to the error
# channel, which Windows PowerShell would otherwise treat as an error.
function Show-Tools {
    $ErrorActionPreference = "Continue"
    $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User")
    $missing = 0
    Say "  Check:" "Cyan"
    foreach ($t in @(@("py", "--version"), @("javac", "-version"), @("java", "-version"), @("gcc", "--version"), @("g++", "--version"), @("sqlite3", "--version"))) {
        $cmd = Get-Command $t[0] -CommandType Application -ErrorAction SilentlyContinue | Where-Object { $_.Source -notlike "*\WindowsApps\*" } | Select-Object -First 1
        if ($cmd) {
            $v = [string](cmd /c ('"' + $cmd.Source + '" ' + $t[1] + ' 2>&1') | Select-Object -First 1)
            Say ("  OK       " + $t[0].PadRight(6) + " " + $v.Trim()) "Green"
        } else { Say ("  MISSING  " + $t[0]) "Red"; $missing++ }
    }
    return $missing
}
# A tool the exam room would use: found on the PATH (not the Microsoft Store placeholder). Returns @{ Path; Version } or $null.
function Get-Tool([string]$name, [string]$verArg) {
    $ErrorActionPreference = "Continue"
    $cmd = Get-Command $name -CommandType Application -ErrorAction SilentlyContinue | Where-Object { $_.Source -notlike "*\WindowsApps\*" } | Select-Object -First 1
    if (-not $cmd) { return $null }
    $v = [string](cmd /c ('"' + $cmd.Source + '" ' + $verArg + ' 2>&1') | Select-Object -First 1)
    return @{ Path = $cmd.Source; Version = $v.Trim() }
}
# What is already on this PC and good enough for the exam room -> that part is skipped.
#   Python: Python 3 (py launcher or python)   Java: the JDK (javac, not only java)   C/C++: both gcc and g++
function Get-Existing {
    $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User")
    if ($env:EXAMSETUP_TEST_PATH) { $env:Path = $env:EXAMSETUP_TEST_PATH }     # tests only: pretend this is the PATH
    $r = @{ Python = $null; Java = $null; GCC = $null; SQLite = $null }
    $sq = Get-Tool "sqlite3" "--version"
    if ($sq -and $sq.Version -match '^3\.(\d+)' -and [int]$Matches[1] -ge 37) { $r.SQLite = "SQLite " + ($sq.Version -split ' ')[0] + "   (" + $sq.Path + ")" }   # 3.37+ has the safe mode the exam room needs
    foreach ($n in "py", "python", "python3") {
        $t = Get-Tool $n "--version"
        if ($t -and $t.Version -match '^Python 3\.') { $r.Python = $t.Version + "   (" + $t.Path + ")"; break }
    }
    $jc = Get-Tool "javac" "-version"
    if ($jc -and $jc.Version -match '^javac \d') { $r.Java = $jc.Version + "   (" + $jc.Path + ")" }
    $gc = Get-Tool "gcc" "--version"; $gp = Get-Tool "g++" "--version"
    if ($gc -and $gp -and $gc.Version -match 'gcc' -and $gp.Version -match 'g\+\+') {
        # found is not enough: it must really compile and run a C and a C++ program (a GCC in a folder whose
        # name has a space - e.g. C:\Program Files - cannot link, and is replaced instead of skipped)
        $why = Test-Gcc $gc.Path $gp.Path
        if ($why) { $script:GccBroken = (Split-Path $gc.Path) + " - " + $why }
        else { $r.GCC = $gc.Version + "  /  g++ too   (" + (Split-Path $gc.Path) + ")" }
    }
    return $r
}
# Compile and run a tiny C and C++ program. Returns "" when both work, else what went wrong.
function Test-Gcc([string]$gcc, [string]$gpp) {
    $ErrorActionPreference = "Continue"
    $t = Join-Path $env:TEMP ("gcctest_" + [guid]::NewGuid().ToString("N")); New-Item -ItemType Directory $t | Out-Null
    try {
        [IO.File]::WriteAllText("$t\a.c", "#include <stdio.h>`nint main(void){ int a,b; scanf(""%d %d"",&a,&b); printf(""%d\n"",a+b); return 0; }`n")
        [IO.File]::WriteAllText("$t\b.cpp", "#include <iostream>`nint main(){ int a,b; std::cin>>a>>b; std::cout<<a*b<<std::endl; }`n")
        [IO.File]::WriteAllText("$t\in.txt", "3 4`r`n")
        $o = cmd /c ('"' + $gcc + '" "' + $t + '\a.c" -o "' + $t + '\a.exe" 2>&1'); if ($LASTEXITCODE -ne 0) { return ("C does not compile: " + ([string]($o | Where-Object { $_ -match 'error|cannot' } | Select-Object -First 1)).Trim()) }
        $o = cmd /c ('"' + $gpp + '" "' + $t + '\b.cpp" -o "' + $t + '\b.exe" 2>&1'); if ($LASTEXITCODE -ne 0) { return ("C++ does not compile: " + ([string]($o | Where-Object { $_ -match 'error|cannot' } | Select-Object -First 1)).Trim()) }
        $c = [string](cmd /c ('"' + $t + '\a.exe" < "' + $t + '\in.txt"')); $cp = [string](cmd /c ('"' + $t + '\b.exe" < "' + $t + '\in.txt"'))
        if ($c.Trim() -ne "7" -or $cp.Trim() -ne "12") { return "compiled programs do not run correctly" }
        return ""
    } finally { Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue }
}

if ($Verify) {
    $m = Show-Tools
    Say ""
    if ($m) { Say "  Some tools are missing - run Install_Compilers.bat." "Red"; exit 1 }
    Say "  Everything is installed. Students can run their code in the exam room (F5 / R)." "Green"; exit 0
}

if (-not [Environment]::Is64BitOperatingSystem) { Say "  This PC runs 32-bit Windows - these installers need 64-bit Windows 10 or 11." "Red"; exit 1 }

# 1) the installers that will be used are complete and genuine (official SHA-256 fingerprints)
function Test-Installers([string[]]$keys) {
    $n = 0
    foreach ($k in $keys) {
        $p = Join-Path $inst $files[$k].File
        if (-not (Test-Path -LiteralPath $p)) { Say ("  MISSING  installer " + $files[$k].File) "Red"; $n++; continue }
        $h = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash
        if ($h -ne $files[$k].Sha) { Say ("  DAMAGED  installer " + $files[$k].File + " (fingerprint does not match - copy it again)") "Red"; $n++ }
        else { Say ("  OK       installer " + $files[$k].File) "Green" }
    }
    return $n
}

if ($Check) {
    if ((Test-Installers @($files.Keys))) { Say ""; Say "  Fix the files above first." "Red"; exit 1 }
    # test the C/C++ compiler without installing anything: unpack to a temporary folder and compile a program
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tmp = Join-Path $env:TEMP ("gcc_check_" + [guid]::NewGuid().ToString("N")); New-Item -ItemType Directory $tmp | Out-Null
    try {
        Say "  (check) unpacking GCC to a temporary folder ..." "Gray"
        [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $inst $files.GCC.File), $tmp)
        $gcc = Join-Path $tmp "mingw64\bin\gcc.exe"; $gpp = Join-Path $tmp "mingw64\bin\g++.exe"
        $env:Path = (Join-Path $tmp "mingw64\bin") + ";" + $env:Path       # as after the real install: GCC's folder is on the PATH (C++ needs its runtime files)
        [IO.File]::WriteAllText("$tmp\t.c", "#include <stdio.h>`nint main(void){ int a,b; scanf(""%d %d"",&a,&b); printf(""%d\n"",a+b); return 0; }`n")
        [IO.File]::WriteAllText("$tmp\t.cpp", "#include <iostream>`nint main(){ int a,b; std::cin>>a>>b; std::cout<<a*b<<std::endl; }`n")
        cmd /c ('"' + $gcc + '" "' + $tmp + '\t.c" -o "' + $tmp + '\tc.exe" 2>&1') | Out-Null
        cmd /c ('"' + $gpp + '" "' + $tmp + '\t.cpp" -o "' + $tmp + '\tcpp.exe" 2>&1') | Out-Null
        [IO.File]::WriteAllText("$tmp\in.txt", "3 4`r`n")
        $c = (cmd /c ('"' + $tmp + '\tc.exe" < "' + $tmp + '\in.txt"')); $cp = (cmd /c ('"' + $tmp + '\tcpp.exe" < "' + $tmp + '\in.txt"'))
        Say ("  (check) " + [string](cmd /c ('"' + $gcc + '" --version 2>&1') | Select-Object -First 1)) "Gray"
        if ("$c".Trim() -eq "7" -and "$cp".Trim() -eq "12") { Say "  (check) C and C++ programs compile and run: OK" "Green" } else { Say ("  (check) compiler test FAILED (C gave '" + $c + "', C++ gave '" + $cp + "')") "Red"; exit 1 }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    # SQLite: unpack to a temporary folder and run a query in safe mode (as the exam room does)
    $tmp = Join-Path $env:TEMP ("sqlite_check_" + [guid]::NewGuid().ToString("N")); New-Item -ItemType Directory $tmp | Out-Null
    try {
        [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $inst $files.SQLite.File), $tmp)
        [IO.File]::WriteAllText("$tmp\q.sql", "CREATE TABLE t(n NUMBER); INSERT INTO t VALUES (20); INSERT INTO t VALUES (22); SELECT SUM(n) FROM t;`n")
        $s = [string](cmd /c ('"' + $tmp + '\sqlite3.exe" -safe -batch :memory: < "' + $tmp + '\q.sql" 2>&1'))
        if ($s.Trim() -eq "42") { Say ("  (check) SQLite " + ([string](cmd /c ('"' + $tmp + '\sqlite3.exe" --version')) -split ' ')[0] + " runs SQL in safe mode: OK") "Green" } else { Say ("  (check) SQLite test FAILED (gave '" + $s + "')") "Red"; exit 1 }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    $sigP = (Get-AuthenticodeSignature (Join-Path $inst $files.Python.File)); $sigJ = (Get-AuthenticodeSignature (Join-Path $inst $files.Java.File))
    Say ("  (check) Python installer signed by: " + $sigP.SignerCertificate.Subject.Split(",")[0] + "  [" + $sigP.Status + "]") "Gray"
    Say ("  (check) Java installer signed by:   " + $sigJ.SignerCertificate.Subject.Split(",")[0] + "  [" + $sigJ.Status + "]") "Gray"
    Say ""; Say "  Check finished - nothing was installed." "Cyan"; exit 0
}

# 2) what is already installed: skipped, its version shown
$have = Get-Existing
Say ""; Say "  Already on this PC:" "Cyan"
$labels = [ordered]@{ Python = "Python"; Java = "Java JDK"; GCC = "GCC / G++"; SQLite = "SQLite" }
foreach ($k in $labels.Keys) {
    if ($have[$k] -and -not $Force) { Say ("  SKIP     " + $labels[$k].PadRight(10) + " already installed: " + $have[$k]) "Yellow" }
    elseif ($have[$k]) { Say ("  FOUND    " + $labels[$k].PadRight(10) + " " + $have[$k] + "  - installing anyway (-Force)") "Gray" }
    elseif ($k -eq "GCC" -and $script:GccBroken) { Say ("  BROKEN   " + $labels[$k].PadRight(10) + " found, but it cannot compile: " + $script:GccBroken) "Red"; Say "           -> a working GCC / G++ will be installed in its place" "Gray" }
    else { Say ("  MISSING  " + $labels[$k].PadRight(10) + " will be installed") "Gray" }
}
$todo = @($labels.Keys | Where-Object { $Force -or -not $have[$_] })
if ($todo.Count -eq 0) { Say ""; Say "  Nothing to install - everything is already here." "Green"; Say ""; [void](Show-Tools); exit 0 }
Say ""
if ((Test-Installers $todo)) { Say ""; Say "  Fix the files above first. Nothing was installed." "Red"; exit 1 }

# 3) administrator rights are needed (installs for all users, changes the system PATH)
$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $admin) { Say ""; Say "  Please run Install_Compilers.bat (it asks for administrator rights)." "Red"; exit 1 }

# 4) Python (all users, adds itself to PATH, py launcher)
if ($todo -contains "Python") {
    Say ""; Say "  Installing Python 3.13 ..." "Cyan"
    $p = Start-Process (Join-Path $inst $files.Python.File) -ArgumentList "/quiet InstallAllUsers=1 PrependPath=1 Include_launcher=1 InstallLauncherAllUsers=1 Include_test=0" -Wait -PassThru
    if ($p.ExitCode -in 0, 1638, 3010) { Say "  Python: done" "Green" } else { Say ("  Python: installer ended with code " + $p.ExitCode) "Red"; $bad++ }
}

# 5) Java JDK 21 (all features: adds java/javac to PATH and sets JAVA_HOME)
if ($todo -contains "Java") {
    Say "  Installing Java JDK 21 ..." "Cyan"
    $p = Start-Process "msiexec.exe" -ArgumentList ('/i "' + (Join-Path $inst $files.Java.File) + '" ADDLOCAL=ALL /qn /norestart') -Wait -PassThru
    if ($p.ExitCode -in 0, 1638, 3010) { Say "  Java: done" "Green" } else { Say ("  Java: installer ended with code " + $p.ExitCode) "Red"; $bad++ }
}

# 6) GCC / G++ - unpacked to C:\WinLibs. NOT under "Program Files": this GCC cannot link programs when its
#    folder name contains a space. Its bin folder goes FIRST in the system PATH, so it is the one used.
if ($todo -contains "GCC") {
Say "  Installing GCC / G++ (unpacking, about a minute) ..." "Cyan"
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $dest = Join-Path $env:SystemDrive "WinLibs"
    if (Test-Path -LiteralPath (Join-Path $dest "mingw64")) { Remove-Item -LiteralPath (Join-Path $dest "mingw64") -Recurse -Force }
    New-Item -ItemType Directory -Force $dest | Out-Null
    [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $inst $files.GCC.File), $dest)
    $bin = Join-Path $dest "mingw64\bin"
    # an older version of this tool put GCC in Program Files\WinLibs (cannot link): remove it
    $old = Join-Path $env:ProgramFiles "WinLibs"
    if (Test-Path -LiteralPath $old) { try { Remove-Item -LiteralPath $old -Recurse -Force; Say ("  removed the old, broken copy in " + $old) "Gray" } catch { } }
    $mp = [Environment]::GetEnvironmentVariable("Path", "Machine")
    $keep = @($mp -split ";" | Where-Object { $_ -and ($_.TrimEnd("\") -ne $bin) -and ($_ -notlike "*\WinLibs\mingw64\bin*") })
    [Environment]::SetEnvironmentVariable("Path", (@($bin) + $keep) -join ";", "Machine")
    $why = Test-Gcc (Join-Path $bin "gcc.exe") (Join-Path $bin "g++.exe")
    if ($why) { Say ("  GCC / G++: installed, but the test failed: " + $why) "Red"; $bad++ }
    else { Say ("  GCC / G++: done (" + $bin + ") - a C and a C++ test program compiled and ran") "Green" }
} catch { Say ("  GCC / G++: " + $_.Exception.Message) "Red"; $bad++ }
}

# 7) SQLite (for SQL questions) - one small program, unpacked to C:\ExamTools\SQLite and added to the system PATH
if ($todo -contains "SQLite") {
    Say "  Installing SQLite ..." "Cyan"
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $dest = Join-Path $env:SystemDrive "ExamTools\SQLite"
        if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Recurse -Force }
        New-Item -ItemType Directory -Force $dest | Out-Null
        [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $inst $files.SQLite.File), $dest)
        $mp = [Environment]::GetEnvironmentVariable("Path", "Machine")
        $keep = @($mp -split ";" | Where-Object { $_ -and ($_.TrimEnd("\") -ne $dest) })
        [Environment]::SetEnvironmentVariable("Path", (@($keep) + $dest) -join ";", "Machine")
        [IO.File]::WriteAllText("$env:TEMP\sqlite_setup_test.sql", "SELECT 6*7;`n")
        $s = [string](cmd /c ('"' + $dest + '\sqlite3.exe" -safe -batch :memory: < "' + $env:TEMP + '\sqlite_setup_test.sql" 2>&1'))
        Remove-Item "$env:TEMP\sqlite_setup_test.sql" -ErrorAction SilentlyContinue
        if ($s.Trim() -eq "42") { Say ("  SQLite: done (" + $dest + ") - a test query ran") "Green" } else { Say ("  SQLite: installed, but the test query failed: " + $s) "Red"; $bad++ }
    } catch { Say ("  SQLite: " + $_.Exception.Message) "Red"; $bad++ }
}

# 8) check: what a NEW window will find
Say ""
$bad += (Show-Tools)
Say ""
if ($bad) { Say "  Some parts did not install - see the red lines above." "Red"; exit 1 }
Say "  All done. Students can now run their code in the exam room (F5 / R)." "Green"
exit 0
