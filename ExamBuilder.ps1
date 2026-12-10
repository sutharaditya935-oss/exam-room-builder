# =====================================================================
#  EXAM ROOM BUILDER  (faculty app, Windows)
#  - Create an exam: Q.1, Q.2 ... with sub-parts (a), (b) ..., marks, CO,
#    Bloom level, answer type, starter code, test cases, faculty password.
#  - Generate a ready-to-copy student EXAM ROOM from it.
#  - Generate the GMIU QUESTION PAPER (faculty + student versions) as
#    Word .docx and PDF (PDF needs Microsoft Word on this PC).
#  Start it with "Exam Room Builder.bat" (double-click).
# =====================================================================

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

$AppName      = "Exam Room Builder"
$AppDir       = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$TemplatePath = Join-Path $AppDir "RoomTemplate\ExamRoom.ps1"
$SealCorePath = Join-Path $AppDir "RoomTemplate\seal_core.ps1"   # PBKDF2-SHA512 + AES + HMAC (shared with the student launcher)
$LaunchPath   = Join-Path $AppDir "RoomTemplate\launch.ps1"      # student-side unlock launcher for a sealed room
$RepairBatPath = Join-Path $AppDir "RoomTemplate\Repair_PATH.bat" # shipped in every student room: fixes a broken system PATH if the room won't start
$RepairPs1Path = Join-Path $AppDir "RoomTemplate\Repair_PATH.ps1"
$Utf8NoBom    = New-Object System.Text.UTF8Encoding($false)

function Show-Msg([string]$text, [string]$icon = "Information", [string]$buttons = "OK") {
    return [System.Windows.MessageBox]::Show($text, $AppName, [System.Windows.MessageBoxButton]$buttons, [System.Windows.MessageBoxImage]$icon)
}

try {

# ---- requirements: Windows PowerShell 5 and .NET Framework 4.5+ (both built into every Windows 10 and 11) ----
$needs = @()
if ($PSVersionTable.PSVersion.Major -lt 5) { $needs += "Windows PowerShell 5.1 (this PC has " + $PSVersionTable.PSVersion + ") - install Windows Management Framework 5.1 from Microsoft" }
$netRelease = 0; try { $netRelease = [int](Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -ErrorAction Stop).Release } catch { }
if ($netRelease -lt 378389) { $needs += ".NET Framework 4.5 or newer (install .NET Framework 4.8 from Microsoft, or run Windows Update)" }
if ($ExecutionContext.SessionState.LanguageMode -ne "FullLanguage") { $needs += "PowerShell is locked down on this PC (" + $ExecutionContext.SessionState.LanguageMode + " mode) - ask the IT department to allow PowerShell scripts" }
if ($needs.Count) { throw ("This PC is missing what $AppName needs:`r`n`r`n- " + ($needs -join "`r`n- ")) }

if (-not ("ExamRoom.TestCase" -as [type])) {
    Add-Type -TypeDefinition @"
namespace ExamRoom {
    public class TestCase {
        public string Input { get; set; }
        public string Expected { get; set; }
        public TestCase() { Input = ""; Expected = ""; }
    }
}
"@
}
# The modern Windows folder picker (the Explorer-style one with an address bar, Quick access and
# Downloads), opened on top of the window that asked for it.
if (-not ("ExamUi.FolderPicker" -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
namespace ExamUi {
    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")] class FileOpenDialogCo { }
    [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItem {
        void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdn, out IntPtr name);
        void GetAttributes(uint mask, out uint attrs);
        void Compare(IShellItem psi, uint hint, out int order);
    }
    [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IFileDialog {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint count, IntPtr specs);
        void SetFileTypeIndex(uint index);
        void GetFileTypeIndex(out uint index);
        void Advise(IntPtr sink, out uint cookie);
        void Unadvise(uint cookie);
        void SetOptions(uint fos);
        void GetOptions(out uint fos);
        void SetDefaultFolder(IShellItem psi);
        void SetFolder(IShellItem psi);
        void GetFolder(out IShellItem psi);
        void GetCurrentSelection(out IShellItem psi);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
        void GetFileName(out IntPtr name);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
        void GetResult(out IShellItem psi);
    }
    public static class FolderPicker {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        static extern void SHCreateItemFromParsingName(string path, IntPtr pbc, ref Guid riid, out IShellItem item);
        // Returns the chosen folder, or null when cancelled. Throws if the dialog cannot be shown.
        public static string Pick(IntPtr owner, string title, string startFolder) {
            IFileDialog dlg = (IFileDialog)new FileOpenDialogCo();
            try {
                uint fos; dlg.GetOptions(out fos);
                dlg.SetOptions(fos | 0x20 | 0x40 | 0x800);   // PICKFOLDERS | FORCEFILESYSTEM | PATHMUSTEXIST
                if (!string.IsNullOrEmpty(title)) dlg.SetTitle(title);
                if (!string.IsNullOrEmpty(startFolder) && System.IO.Directory.Exists(startFolder)) {
                    try {
                        Guid iid = typeof(IShellItem).GUID; IShellItem start;
                        SHCreateItemFromParsingName(startFolder, IntPtr.Zero, ref iid, out start);
                        dlg.SetFolder(start);
                    } catch { }
                }
                int hr = dlg.Show(owner);
                if (hr == unchecked((int)0x800704C7)) return null;     // cancelled
                if (hr != 0) Marshal.ThrowExceptionForHR(hr);
                IShellItem item; dlg.GetResult(out item);
                IntPtr p; item.GetDisplayName(0x80058000, out p);     // SIGDN_FILESYSPATH
                try { return Marshal.PtrToStringUni(p); } finally { Marshal.FreeCoTaskMem(p); }
            } finally { Marshal.ReleaseComObject(dlg); }
        }
    }
}
"@
}
# Ask for a folder. $owner = the WPF window the picker belongs to (it opens on top of it).
function Select-Folder([string]$title, [string]$startFolder, $owner) {
    $h = [IntPtr]::Zero
    if ($owner -and $owner.IsVisible) { $h = (New-Object System.Windows.Interop.WindowInteropHelper $owner).Handle }
    try { return [ExamUi.FolderPicker]::Pick($h, $title, $startFolder) }
    catch {
        # very old / locked-down Windows: the classic folder tree
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = $title; $dlg.ShowNewFolderButton = $true
        if ($startFolder -and (Test-Path -LiteralPath $startFolder)) { $dlg.SelectedPath = $startFolder }
        $w = $null
        if ($h -ne [IntPtr]::Zero) { $w = New-Object System.Windows.Forms.NativeWindow; $w.AssignHandle($h) }
        try { if ($dlg.ShowDialog($w) -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath } }
        finally { if ($w) { $w.ReleaseHandle() } }
        return $null
    }
}
if (-not (Test-Path -LiteralPath $TemplatePath)) { throw "The room template is missing: $TemplatePath" }
if (Test-Path -LiteralPath $SealCorePath) { . $SealCorePath }   # load Protect-Sealed / Unprotect-Sealed for the room-lock feature

# Lock an already-generated student room folder behind an exam code: pack exam.json + ExamRoom.ps1 into
# room.sealed (authenticated encryption, key from the code), ship the launcher, and remove the plaintext.
function Seal-RoomFolder([string]$studentDir, [string]$studentZip, [string]$code) {
    if (-not (Get-Command Protect-Sealed -ErrorAction SilentlyContinue)) { throw "seal_core.ps1 is missing from RoomTemplate." }
    $examPath = Join-Path $studentDir "exam.json"
    $roomPath = Join-Path $studentDir "ExamRoom.ps1"
    if (-not (Test-Path -LiteralPath $examPath) -or -not (Test-Path -LiteralPath $roomPath)) { throw "room files not found to lock." }
    $payload = [ordered]@{
        examjson = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($examPath))
        roomps1  = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($roomPath))
    }
    $plain  = [System.Text.Encoding]::UTF8.GetBytes(($payload | ConvertTo-Json -Compress))
    $sealed = Protect-Sealed $plain $code
    ($sealed | ConvertTo-Json) | Set-Content -LiteralPath (Join-Path $studentDir "room.sealed") -Encoding UTF8
    # Fold seal_core.ps1 INTO launch.ps1 as a gzip+base64 blob, so the student room ships ONE launcher and
    # no separate, obviously-editable seal_core.ps1. (Obfuscation only - it never needs a secret to run, so it
    # cannot be truly encrypted; but editing it still only BREAKS the opener, never reveals the exam.)
    $scBytes = [System.Text.Encoding]::UTF8.GetBytes([System.IO.File]::ReadAllText($SealCorePath))
    $ms = New-Object System.IO.MemoryStream
    $gz = New-Object System.IO.Compression.GZipStream($ms, [System.IO.Compression.CompressionMode]::Compress)
    $gz.Write($scBytes, 0, $scBytes.Length); $gz.Close()
    $blob = [Convert]::ToBase64String($ms.ToArray()); $ms.Dispose()
    $bootstrap = @'
$b=[Convert]::FromBase64String('__BLOB__')
$ms=New-Object System.IO.MemoryStream(,$b)
$gz=New-Object System.IO.Compression.GZipStream($ms,[System.IO.Compression.CompressionMode]::Decompress)
$rd=New-Object System.IO.StreamReader($gz)
. ([ScriptBlock]::Create($rd.ReadToEnd()))
$rd.Dispose();$gz.Dispose();$ms.Dispose()
'@.Replace('__BLOB__', $blob)
    $launchText = [System.IO.File]::ReadAllText($LaunchPath).Replace('#__SEALCORE_BOOTSTRAP__', $bootstrap)
    if ($launchText -notmatch [regex]::Escape($blob.Substring(0, [Math]::Min(16, $blob.Length)))) { throw "launch.ps1 has no #__SEALCORE_BOOTSTRAP__ marker - reinstall Exam Room Builder." }
    [System.IO.File]::WriteAllText((Join-Path $studentDir "launch.ps1"), $launchText, $Utf8NoBom)
    # the sealed Start_Exam.bat runs launch.ps1 (which asks for the code) instead of ExamRoom.ps1 directly
    $bat = @(
        '@echo off',
        'set "EXAMPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"',
        'if not exist "%EXAMPS%" set "EXAMPS=powershell"',
        'if not exist "%~dp0launch.ps1" goto missing',
        '"%EXAMPS%" -ExecutionPolicy Bypass -NoProfile -STA -File "%~dp0launch.ps1"',
        'goto :eof',
        ':missing',
        'echo.',
        'echo   launch.ps1 was not found next to this file. Extract the whole exam zip first.',
        'echo.',
        'pause') -join "`r`n"
    [System.IO.File]::WriteAllText((Join-Path $studentDir "Start_Exam.bat"), $bat, $Utf8NoBom)
    # remove the plaintext room: only room.sealed + launcher remain
    Remove-Item -LiteralPath $examPath -Force
    Remove-Item -LiteralPath $roomPath -Force
    # rebuild the student zip from the now-sealed folder
    if ($studentZip -and (Test-Path -LiteralPath $studentZip)) { Remove-Item -LiteralPath $studentZip -Force }
    if ($studentZip) { Compress-Archive -Path (Join-Path $studentDir "*") -DestinationPath $studentZip -Force }
}

# ---------------- data ----------------
$TypeCodes   = @("java", "c", "cpp", "python", "pyjava", "sql", "oracle", "text")
$TypeNames   = @("Java", "C", "C++", "Python", "Python or Java (student picks)", "SQL (SQLite practice)", "Oracle SQL / PL/SQL (Oracle XE)", "Theory (text answer)")
$BloomLevels = @("Remember", "Understand", "Apply", "Analyze", "Evaluate", "Create")
$BloomCodes  = @("R", "U", "A", "N", "E", "C")

# What the student room keeps of the faculty password: a salted, slow PBKDF2 value of its SHA-256, so the
# password cannot be guessed from the room's exam.json (the room checks it with Test-FacultyPassword).
function New-PasswordVerifier([string]$passwordHash) {
    $salt = New-Object byte[] 16; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
    $rounds = 50000          # about 1 second per check on a normal laptop (.NET Framework PBKDF2-SHA1, one 20-byte block)
    $kdf = New-Object System.Security.Cryptography.Rfc2898DeriveBytes(([System.Text.Encoding]::UTF8.GetBytes($passwordHash)), $salt, $rounds)
    $key = [Convert]::ToBase64String($kdf.GetBytes(20)); $kdf.Dispose()
    return ('pbkdf2$' + $rounds + '$' + [Convert]::ToBase64String($salt) + '$' + $key)
}
# EXAM START CODE: the questions in the student's exam.json are encrypted (AES-256 + HMAC-SHA256, keys from
# PBKDF2 of the code); the room asks for the code the faculty announces in the hall. 8 characters from 31
# easy-to-read ones (no 0/O, 1/I/L) = about 850 billion codes.
function New-StartCode {
    $alpha = "23456789ABCDEFGHJKMNPQRSTUVWXYZ"; $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $b = New-Object byte[] 1; $c = ""
    while ($c.Length -lt 8) { $rng.GetBytes($b); if ($b[0] -lt 248) { $c += $alpha[$b[0] % 31] } }      # 248 = 8 x 31: no bias
    return ($c.Substring(0, 4) + "-" + $c.Substring(4))
}
function Get-StartCodeKeys([string]$code, [byte[]]$salt, [int]$rounds) {
    $norm = ($code.ToUpper() -replace '[^A-Z0-9]', '')
    $kdf = New-Object System.Security.Cryptography.Rfc2898DeriveBytes(([System.Text.Encoding]::UTF8.GetBytes($norm)), $salt, $rounds)
    $m = $kdf.GetBytes(20); $kdf.Dispose()
    $sha = [System.Security.Cryptography.SHA256]::Create()
    return @{ Enc = $sha.ComputeHash([byte[]]([System.Text.Encoding]::ASCII.GetBytes("enc") + $m)); Mac = $sha.ComputeHash([byte[]]([System.Text.Encoding]::ASCII.GetBytes("mac") + $m)) }
}
function Protect-Questions([string]$json, [string]$code) {
    $salt = New-Object byte[] 16; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
    $rounds = 50000
    $k = Get-StartCodeKeys $code $salt $rounds
    $aes = [System.Security.Cryptography.Aes]::Create(); $aes.KeySize = 256; $aes.Key = $k.Enc; $aes.Mode = "CBC"; $aes.Padding = "PKCS7"; $aes.GenerateIV()
    $plain = [System.Text.Encoding]::UTF8.GetBytes($json)
    $data = $aes.CreateEncryptor().TransformFinalBlock($plain, 0, $plain.Length)
    $mac = ([System.Security.Cryptography.HMACSHA256]::new($k.Mac)).ComputeHash([byte[]]($aes.IV + $data))
    $o = [ordered]@{ Salt = [Convert]::ToBase64String($salt); Rounds = $rounds; IV = [Convert]::ToBase64String($aes.IV); Data = [Convert]::ToBase64String($data); Mac = [Convert]::ToBase64String($mac) }
    $aes.Dispose()
    return $o
}
function Get-Sha256([string]$s) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    (($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($s))) | ForEach-Object { $_.ToString("x2") }) -join ""
}
# Bloom name or letter -> index 0..5 (R U A N E C), or -1
function Get-BloomIndex([string]$b) {
    $t = ([string]$b).Trim()
    for ($i = 0; $i -lt 6; $i++) { if ($t -ieq $BloomLevels[$i] -or $t -ieq $BloomCodes[$i]) { return $i } }
    if ($t -ieq "Analyse") { return 3 }
    return -1
}

function Get-DefaultStarter([string]$type, [string]$className) {
    # a ready-to-run skeleton for each language: the usual imports, reading input, and where to write
    $lines = switch ($type) {
        "java" { @(
            "import java.util.Scanner;",
            "",
            "public class $className {",
            "    public static void main(String[] args) {",
            "        Scanner sc = new Scanner(System.in);",
            "",
            "        // read the input, e.g.:  int n = sc.nextInt();   String line = sc.nextLine();",
            "        // write your code here",
            "",
            "        sc.close();",
            "    }",
            "}") }
        "c" { @(
            "#include <stdio.h>",
            "#include <stdlib.h>",
            "#include <string.h>",
            "",
            "int main(void) {",
            "    // read the input, e.g.:  int n; scanf(""%d"", &n);",
            "    // write your code here",
            "",
            "    return 0;",
            "}") }
        "cpp" { @(
            "#include <iostream>",
            "#include <string>",
            "#include <vector>",
            "using namespace std;",
            "",
            "int main() {",
            "    // read the input, e.g.:  int n; cin >> n;",
            "    // write your code here",
            "",
            "    return 0;",
            "}") }
        "python" { @(
            "def main():",
            "    # read the input, e.g.:  n = int(input())   or   a, b = map(int, input().split())",
            "    # write your code here",
            "    pass",
            "",
            "",
            "if __name__ == ""__main__"":",
            "    main()") }
        "sql" { @(
            "-- Write your SQL statements below. End every statement with a semicolon ;",
            "-- The question's tables and sample data are already loaded when you run (F5).",
            "-- Oracle style works: DESC table, FROM dual, MINUS, COMMIT, ROLLBACK, SAVEPOINT.",
            "") }
        "oracle" { @(
            "-- Write your Oracle SQL / PL/SQL below. This runs on real Oracle Database XE.",
            "-- The question's tables and sample data are already loaded when you run (F5).",
            "-- End each SQL statement with ;  End each PL/SQL block with a line containing only /",
            "-- Show output from PL/SQL with DBMS_OUTPUT.PUT_LINE(...).",
            "") }
        default { @() }
    }
    if (-not $lines) { return "" }
    return (($lines -join "`r`n") + "`r`n")
}
# ---- SQL (SQLite) with an Oracle-style layer: shared by ExamBuilder.ps1 and ExamRoom.ps1 ----
# The student writes Oracle-style SQL; before it runs in SQLite (safe mode, in-memory database):
#  - DUAL, USER_TABLES, ALL_TABLES, TAB, USER_VIEWS exist (temporary views, invisible to the student's tables)
#  - DESC / DESCRIBE table     -> the table's columns
#  - MINUS                     -> EXCEPT
#  - SYSDATE                   -> CURRENT_DATE
#  - COMMIT / ROLLBACK         -> work like Oracle (there is always an open transaction)
#  - SQL*Plus-only lines (/, SET SERVEROUTPUT ..., SET LINESIZE ..., CLEAR SCREEN, SPOOL, COLUMN ... FORMAT) are ignored
$SqlPrelude = @'
PRAGMA foreign_keys = ON;
CREATE TEMP VIEW dual AS SELECT 'X' AS dummy;
CREATE TEMP VIEW user_tables AS SELECT upper(name) AS table_name FROM main.sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite%';
CREATE TEMP VIEW all_tables AS SELECT 'STUDENT' AS owner, table_name FROM user_tables;
CREATE TEMP VIEW tab AS SELECT table_name AS tname, 'TABLE' AS tabtype FROM user_tables;
CREATE TEMP VIEW user_views AS SELECT upper(name) AS view_name, sql AS text FROM main.sqlite_master WHERE type = 'view';
BEGIN;
'@
function Convert-OracleSql([string]$sql) {
    if (-not $sql) { return "" }
    $sql = $sql -replace "`r", ""
    # code / 'string' / -- comment / /* comment */ : change only the code parts
    $parts = [regex]::Split($sql, "('(?:[^']|'')*'|--[^\n]*|/\*[\s\S]*?\*/)")
    for ($i = 0; $i -lt $parts.Count; $i += 2) {
        $c = $parts[$i]
        $c = [regex]::Replace($c, '(?im)^[ \t]*/[ \t]*$', '')
        $c = [regex]::Replace($c, '(?im)^[ \t]*(SET[ \t]+(SERVEROUTPUT|LINESIZE|PAGESIZE|ECHO|FEEDBACK|VERIFY|HEADING|TIMING)\b|CLEAR[ \t]+SCREEN|SPOOL\b|COLUMN[ \t]+\w+[ \t]+FORMAT\b|TTITLE\b|BTITLE\b).*$', '')
        $c = [regex]::Replace($c, '(?im)^([ \t]*)DESC(?:RIBE)?[ \t]+([A-Za-z_][\w$#]*)[ \t]*;?[ \t]*$', {
            param($m)
            $t = $m.Groups[2].Value
            $m.Groups[1].Value + "SELECT name AS ""Name"", CASE WHEN ""notnull"" = 1 OR pk > 0 THEN 'NOT NULL' ELSE '' END AS ""Null?"", upper(type) AS ""Type"" FROM pragma_table_info('" + $t + "');"
        })
        $c = [regex]::Replace($c, '(?i)\bMINUS\b', 'EXCEPT')
        $c = [regex]::Replace($c, '(?i)\bSYSDATE\b', 'CURRENT_DATE')
        $c = [regex]::Replace($c, '(?i)\b(?:BEGIN|START)[ \t]+TRANSACTION\b[ \t]*;', 'COMMIT; BEGIN;')
        $c = [regex]::Replace($c, '(?i)\bCOMMIT(?:[ \t]+WORK)?[ \t]*;', 'COMMIT; BEGIN;')
        $c = [regex]::Replace($c, '(?i)\bROLLBACK(?:[ \t]+WORK)?[ \t]*;', 'ROLLBACK; BEGIN;')
        $parts[$i] = $c
    }
    return ($parts -join "")
}
# The full script SQLite reads: the Oracle layer, the question's tables + sample data, the answer, a test's check query.
function Get-SqlScript([string]$setup, [string]$answer, [string]$check) {
    $s = $SqlPrelude + "`n"
    if ($setup)  { $s += (Convert-OracleSql $setup) + "`n;`n" }
    $s += (Convert-OracleSql $answer) + "`n;`n"
    if ($check)  { $s += (Convert-OracleSql $check) + "`n" }
    return $s
}
# SQLite reports "line N" of that whole script: turn it into the line of the student's answer.
function Get-SqlAnswerOffset([string]$setup) {
    $n = @(($SqlPrelude + "`n") -split "`n").Count - 1
    if ($setup) { $n += @(((Convert-OracleSql $setup) + "`n;`n") -split "`n").Count - 1 }
    return $n
}
function Convert-SqlMessage([string]$text, [int]$offset) {
    return [regex]::Replace([string]$text, '(?i)\b(near |)line (\d+)', {
        param($m)
        $n = [int]$m.Groups[2].Value - $offset
        if ($n -ge 1) { $m.Groups[1].Value + "line " + $n } else { $m.Groups[1].Value + "line " + $m.Groups[2].Value + " (question's tables)" }
    })
}
# sqlite3.exe: on PATH, or where the lab setup puts it (works even when an installer broke PATH)
function Find-Sqlite {
    $c = Get-Command "sqlite3" -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($c) { return $c.Source }
    foreach ($p in @((Join-Path $env:SystemDrive "ExamTools\SQLite\sqlite3.exe"), (Join-Path $env:ProgramFiles "SQLite\sqlite3.exe"))) { if (Test-Path -LiteralPath $p) { return $p } }
    return $null
}
$SqliteArgsTest = "-safe -batch -list -noheader :memory:"       # tests compare this plain output
$SqliteArgsShow = "-safe -batch -table -header :memory:"        # what students and faculty see when they run

# ---- Oracle SQL / PL/SQL on real Oracle Database XE (shared by ExamBuilder.ps1 and ExamRoom.ps1) ----
# The student writes REAL Oracle SQL / PL/SQL. It runs through sqlplus as a LIMITED local sandbox user
# (EXAM_USER) that can only create objects in its own schema - it cannot read other schemas, create users,
# or touch the PC (sqlplus restriction level 3 blocks HOST/SPOOL/EDIT/SAVE). Every run first wipes the
# sandbox schema (so runs are independent), then loads the question's tables (setup), the answer, a check.
$OracleUser    = "EXAM_USER"
$OraclePw      = "ExamBox#2026"
$OracleConnect = "//localhost:1521/XEPDB1"
$OracleReset = @'
set serveroutput off
begin
  for r in (select object_name, object_type from user_objects
            where object_type in ('TABLE','VIEW','SEQUENCE','PROCEDURE','FUNCTION','PACKAGE','TRIGGER','TYPE','SYNONYM','MATERIALIZED VIEW')) loop
    begin
      if r.object_type = 'TABLE' then execute immediate 'drop table "'||r.object_name||'" cascade constraints purge';
      else execute immediate 'drop '||r.object_type||' "'||r.object_name||'"';
      end if;
    exception when others then null;
    end;
  end loop;
end;
/
purge recyclebin;
'@
function Find-Sqlplus {
    $c = Get-Command "sqlplus" -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($c) { return $c.Source }
    if ($env:ORACLE_HOME -and (Test-Path -LiteralPath (Join-Path $env:ORACLE_HOME "bin\sqlplus.exe"))) { return (Join-Path $env:ORACLE_HOME "bin\sqlplus.exe") }
    foreach ($g in @("$env:SystemDrive\app\*\product\*\dbhome*\bin\sqlplus.exe", "${env:ProgramFiles}\Oracle\*\bin\sqlplus.exe")) {
        $hit = @(Get-Item -Path $g -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($hit.Count) { return $hit[0].FullName }
    }
    return $null
}
# Build the sqlplus script: reset the schema, format, load the tables (setup), the answer, then a check query.
# $forShow $true = a readable table for the student/faculty; $false = plain rows for comparing test output.
function Get-OracleScript([string]$setup, [string]$answer, [string]$check, [bool]$forShow) {
    if ($forShow) { $fmt = "set heading on feedback on pagesize 100 linesize 200" }
    else { $fmt = "set heading off feedback off pagesize 0 linesize 1000 trimspool on" }
    $s = "set define off`nwhenever sqlerror continue`nset feedback off heading off`n"
    $s += $OracleReset + "`n"
    if ($setup)  { $s += "`n" + ([string]$setup).TrimEnd() + "`n" }      # load the tables silently (feedback still off)
    $s += $fmt + "`nset serveroutput on size unlimited`n"               # now format, and show only the student's own output
    if ($answer) { $s += "`n" + ([string]$answer).TrimEnd() + "`n" }
    if ($check)  { $s += "`n" + ([string]$check).TrimEnd() + "`n" }
    $s += "`nexit`n"
    return $s
}
# Run SQL in Oracle XE as the sandbox user. Returns Invoke-Program's result plus Connected / ConnectMsg.
function Invoke-Oracle([string]$exe, [string]$setup, [string]$answer, [string]$check, [bool]$forShow) {
    $script = Get-OracleScript $setup $answer $check $forShow
    $r = Invoke-Program $exe ("-S -L -R 3 " + $OracleUser + "/" + $OraclePw + "@" + $OracleConnect) $env:TEMP $script 40
    # sqlplus prints ORA-/PLS-/SP2- errors on stdout; collect them for display
    $errLines = @(($r.Out -split "`r?`n") | Where-Object { $_ -match '^\s*(ORA|PLS|SP2)-\d' })
    if ($errLines.Count) { $r.Err = (($errLines -join "`n") + "`n" + [string]$r.Err).Trim() }
    # could we even connect? (Oracle not installed/running, or the exam user not created yet)
    $cm = [regex]::Match([string]$r.Out + " " + [string]$r.Err, 'ORA-(12541|12514|12154|12505|12528|12560|01017|28000|01034|12570|03113|03114)|TNS-\d+')
    $r.Connected = (-not $cm.Success); $r.ConnectMsg = $cm.Value
    return $r
}

function Get-JavaClass([string]$starter) {
    $m = [regex]::Match([string]$starter, 'public\s+(?:final\s+|abstract\s+)?class\s+([A-Za-z_][A-Za-z0-9_]*)')
    if ($m.Success) { return $m.Groups[1].Value }
    return ""
}
function Get-FreeJavaClass {
    $used = @($script:Exam.Questions | ForEach-Object { Get-JavaClass $_.Starter })
    $k = $script:Exam.Questions.Count + 1
    while ($used -contains ("Q" + $k)) { $k++ }
    return ("Q" + $k)
}

# NOTE: the leading comma stops PowerShell from "unrolling" the (empty) list into nothing
function New-TestList { return ,(New-Object 'System.Collections.ObjectModel.ObservableCollection[ExamRoom.TestCase]') }
function New-Question([bool]$newMain = $true) {
    $q = @{ NewMain = $newMain; Title = ""; Text = ""; Type = "text"; Marks = "5"; CO = "CO1"; Bloom = "Apply"; Starter = ""; Setup = ""; Answer = ""; Tests = (New-TestList); Image = ""; ImageName = "" }
    return $q
}
function New-ExamModel {
    $e = @{
        Title = ""; SubjectCode = ""; Institution = ""; PasswordHash = ""; MaxExits = 3; UseStartCode = $false; LastGenerated = $null
        University = "GYANMANJARI INNOVATIVE UNIVERSITY"; Institute = "GYANMANJARI INSTITUTE OF TECHNOLOGY"
        ExamName = ""; SubjectName = ""; Date = ""; Semester = ""; Time = ""; SetName = "A"
        Instructions = "All Questions are compulsory.`r`nMake suitable assumptions wherever necessary.`r`nFigures to the right indicate full marks."
        BloomWeightage = @(10, 25, 25, 20, 10, 10); COCount = 6
        # sealed submissions: RSA key pair of this exam. Public = lock-only key given to the room;
        # Private = protected with the faculty password (only this app can open submissions)
        KeyPublic = ""; KeyPrivate = ""
        Questions = (New-Object System.Collections.ArrayList)
    }
    return $e
}

# ---------------- encryption (sealed submissions) ----------------
# password -> 64 key bytes (PBKDF2-HMAC-SHA256, 200 000 rounds).
# Own implementation of the standard (RFC 8018) so it also runs on .NET Framework 4.5 / every Windows 10
# build - .NET's own SHA-256 variant needs 4.7.2. It gives exactly the same bytes as .NET's version.
function Get-PasswordKeys([string]$pw, [byte[]]$salt) {
    if (-not ("ExamRoom.Kdf" -as [type])) {
        Add-Type -TypeDefinition @"
using System;
using System.Security.Cryptography;
namespace ExamRoom {
    public static class Kdf {
        public static byte[] Pbkdf2Sha256(byte[] password, byte[] salt, int iterations, int length) {
            byte[] output = new byte[length];
            using (HMACSHA256 hmac = new HMACSHA256(password)) {
                int blocks = (length + 31) / 32;
                for (int b = 1; b <= blocks; b++) {
                    byte[] first = new byte[salt.Length + 4];
                    Buffer.BlockCopy(salt, 0, first, 0, salt.Length);
                    first[salt.Length] = (byte)(b >> 24); first[salt.Length + 1] = (byte)(b >> 16);
                    first[salt.Length + 2] = (byte)(b >> 8); first[salt.Length + 3] = (byte)b;
                    byte[] u = hmac.ComputeHash(first);
                    byte[] t = (byte[])u.Clone();
                    for (int i = 1; i < iterations; i++) {
                        u = hmac.ComputeHash(u);
                        for (int j = 0; j < t.Length; j++) { t[j] ^= u[j]; }
                    }
                    int off = (b - 1) * 32;
                    Array.Copy(t, 0, output, off, Math.Min(32, length - off));
                }
            }
            return output;
        }
    }
}
"@
    }
    return ,[ExamRoom.Kdf]::Pbkdf2Sha256([System.Text.Encoding]::UTF8.GetBytes($pw.Trim()), $salt, 200000, 64)
}
# AES-256-CBC + HMAC-SHA256 with a password; result = base64( salt | iv | cipher | mac )
function Protect-WithPassword([string]$text, [string]$pw) {
    $salt = New-Object byte[] 16; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
    $k = Get-PasswordKeys $pw $salt
    $aes = [System.Security.Cryptography.Aes]::Create(); $aes.KeySize = 256; $aes.Key = [byte[]]$k[0..31]; $aes.GenerateIV()
    $plain = [System.Text.Encoding]::UTF8.GetBytes($text)
    $ct = $aes.CreateEncryptor().TransformFinalBlock($plain, 0, $plain.Length)
    $body = [byte[]]($salt + $aes.IV + $ct)
    $mac = ([System.Security.Cryptography.HMACSHA256]::new([byte[]]$k[32..63])).ComputeHash($body)
    return [Convert]::ToBase64String([byte[]]($body + $mac))
}
# returns the text, or $null if the password is wrong / the data was changed
function Unprotect-WithPassword([string]$b64, [string]$pw) {
    try {
        $all = [Convert]::FromBase64String($b64)
        $salt = [byte[]]$all[0..15]; $iv = [byte[]]$all[16..31]
        $body = [byte[]]$all[0..($all.Length - 33)]; $mac = [byte[]]$all[($all.Length - 32)..($all.Length - 1)]
        $k = Get-PasswordKeys $pw $salt
        $chk = ([System.Security.Cryptography.HMACSHA256]::new([byte[]]$k[32..63])).ComputeHash($body)
        if ([Convert]::ToBase64String($chk) -ne [Convert]::ToBase64String($mac)) { return $null }
        $aes = [System.Security.Cryptography.Aes]::Create(); $aes.KeySize = 256; $aes.Key = [byte[]]$k[0..31]; $aes.IV = $iv
        $ct = [byte[]]$all[32..($all.Length - 33)]
        return [System.Text.Encoding]::UTF8.GetString($aes.CreateDecryptor().TransformFinalBlock($ct, 0, $ct.Length))
    } catch { return $null }
}
# create the exam's key pair; the private key is protected with the faculty password
function New-ExamKeyPair([string]$pw) {
    $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider(3072)
    $rsa.PersistKeyInCsp = $false
    $script:Exam.KeyPublic = $rsa.ToXmlString($false)
    $script:Exam.KeyPrivate = Protect-WithPassword $rsa.ToXmlString($true) $pw
    $rsa.Dispose()
}
# open a sealed .examsub file. Returns @{ Ok; Header; ZipBytes; Error }
function Unprotect-Package([string]$path, $rsa) {
    $res = @{ Ok = $false; Header = $null; ZipBytes = $null; Error = "" }
    try {
        $all = [System.IO.File]::ReadAllBytes($path)
        if ($all.Length -lt 100 -or [System.Text.Encoding]::ASCII.GetString($all, 0, 8) -ne "EXAMSUB1") { $res.Error = "not a sealed submission file"; return $res }
        $pos = 8
        $hl = [BitConverter]::ToInt32($all, $pos); $pos += 4
        $res.Header = [System.Text.Encoding]::UTF8.GetString($all, $pos, $hl) | ConvertFrom-Json; $pos += $hl
        $wl = [BitConverter]::ToInt32($all, $pos); $pos += 4
        $wrapped = New-Object byte[] $wl; [Array]::Copy($all, $pos, $wrapped, 0, $wl); $pos += $wl
        $iv = New-Object byte[] 16; [Array]::Copy($all, $pos, $iv, 0, 16); $pos += 16
        $ctLen = $all.Length - 32 - $pos
        $keys = $rsa.Decrypt($wrapped, $true)
        $bodyLen = $all.Length - 32
        $mac = ([System.Security.Cryptography.HMACSHA256]::new([byte[]]$keys[32..63])).ComputeHash($all, 0, $bodyLen)
        $stored = New-Object byte[] 32; [Array]::Copy($all, $bodyLen, $stored, 0, 32)
        if ([Convert]::ToBase64String($mac) -ne [Convert]::ToBase64String($stored)) { $res.Error = "TAMPERED: the file was changed after it was sealed"; return $res }
        $aes = [System.Security.Cryptography.Aes]::Create(); $aes.KeySize = 256; $aes.Key = [byte[]]$keys[0..31]; $aes.IV = $iv
        $res.ZipBytes = $aes.CreateDecryptor().TransformFinalBlock($all, $pos, $ctLen)
        $res.Ok = $true
    } catch { $res.Error = "cannot be opened with this exam's key (" + $_.Exception.Message + ")" }
    return $res
}

# ---- Q.1 / Q.2 grouping ----
# Main-question number of every question (a question with NewMain starts a new Q).
function Get-MainNumbers {
    $nums = @(); $m = 0
    for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
        if ($i -eq 0 -or $script:Exam.Questions[$i].NewMain) { $m++ }
        $nums += $m
    }
    return ,$nums
}
# "Q.1(a)" style labels ("Q.2" when a main question has only one part).
function Get-QLabels {
    $nums = Get-MainNumbers
    $count = @{}; foreach ($g in $nums) { $count[$g] = 1 + [int]$count[$g] }
    $seen = @{}; $labels = @()
    foreach ($g in $nums) {
        $k = [int]$seen[$g]; $seen[$g] = $k + 1
        if ($count[$g] -eq 1) { $labels += "Q.$g" } else { $labels += ("Q.$g(" + [char](97 + $k) + ")") }
    }
    return ,$labels
}
# List of main questions, each a list of question hashtables.
function Get-MainGroups {
    $groups = New-Object System.Collections.ArrayList
    $nums = Get-MainNumbers
    for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
        if ($groups.Count -lt $nums[$i]) { [void]$groups.Add((New-Object System.Collections.ArrayList)) }
        [void]$groups[$nums[$i] - 1].Add($script:Exam.Questions[$i])
    }
    return ,$groups
}
function Get-QShortTitle($q, [int]$max = 48) {
    $t = ([string]$q.Title).Trim()
    if (-not $t) { $t = (([string]$q.Text).Trim() -split "`r?`n")[0] }
    if (-not $t) { return "(no text yet)" }
    if ($t.Length -gt $max) { $t = $t.Substring(0, $max - 3) + "..." }
    return $t
}

# ---------------- look (shared by every window of the app) ----------------
# Modern light theme: navy header, white cards, rounded inputs and buttons. Icons come from the
# "Segoe MDL2 Assets" font that ships with Windows 10 and 11 (a button shows the glyph in its Tag).
$UiStyles = @"
    <Style TargetType="Button">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#1E293B"/>
      <Setter Property="BorderBrush" Value="#CBD5E1"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="12,6"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Grid>
              <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
              <Border x:Name="Ov" Background="{TemplateBinding Foreground}" CornerRadius="6" Opacity="0"/>
              <StackPanel Orientation="Horizontal" Margin="{TemplateBinding Padding}" HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}">
                <TextBlock x:Name="Ic" Text="{Binding Tag, RelativeSource={RelativeSource TemplatedParent}}" FontFamily="Segoe MDL2 Assets" FontWeight="Normal" FontSize="14" VerticalAlignment="Center" Margin="0,0,8,0"/>
                <ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="True"/>
              </StackPanel>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="Tag" Value="{x:Null}"><Setter TargetName="Ic" Property="Visibility" Value="Collapsed"/></Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ov" Property="Opacity" Value="0.10"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Ov" Property="Opacity" Value="0.20"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#60A5FA"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#2563EB"/><Setter Property="BorderBrush" Value="#2563EB"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style x:Key="Success" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#16A34A"/><Setter Property="BorderBrush" Value="#16A34A"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style x:Key="Warn" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#D97706"/><Setter Property="BorderBrush" Value="#D97706"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style x:Key="Violet" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#7C3AED"/><Setter Property="BorderBrush" Value="#7C3AED"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style x:Key="Ghost" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#14FFFFFF"/><Setter Property="BorderBrush" Value="#33FFFFFF"/><Setter Property="Foreground" Value="White"/>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#0F172A"/>
      <Setter Property="BorderBrush" Value="#CBD5E1"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Focusable="False"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#94A3B8"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#2563EB"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="#F1F5F9"/><Setter Property="Foreground" Value="#64748B"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="PasswordBox">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#0F172A"/>
      <Setter Property="BorderBrush" Value="#CBD5E1"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="PasswordBox">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Focusable="False"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#94A3B8"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#2563EB"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="#0F172A"/>
      <Setter Property="MinHeight" Value="31"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBox">
            <Grid>
              <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <Border x:Name="Bd" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="6">
                      <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,10,0" Data="M0,0 L4,4 L8,0" Stroke="#64748B" StrokeThickness="1.6"/>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#94A3B8"/></Trigger>
                      <Trigger Property="IsChecked" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#2563EB"/></Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter x:Name="Cp" IsHitTestVisible="False" Margin="9,0,26,0" VerticalAlignment="Center"
                                Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
              <TextBox x:Name="PART_EditableTextBox" Style="{x:Null}" Visibility="Hidden" Margin="5,0,24,0" VerticalAlignment="Center"
                       Background="Transparent" BorderThickness="0" Foreground="#0F172A" IsReadOnly="{TemplateBinding IsReadOnly}"/>
              <Popup x:Name="PART_Popup" Placement="Bottom" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
                <Border Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="6" Margin="0,3,0,0" Padding="0,3"
                        MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                  <ScrollViewer><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/></ScrollViewer>
                </Border>
              </Popup>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsEditable" Value="True">
                <Setter TargetName="PART_EditableTextBox" Property="Visibility" Value="Visible"/>
                <Setter TargetName="Cp" Property="Visibility" Value="Hidden"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.55"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ComboBoxItem"><Setter Property="Padding" Value="10,5"/></Style>
    <Style TargetType="CheckBox"><Setter Property="Foreground" Value="#334155"/><Setter Property="Cursor" Value="Hand"/></Style>

    <Style TargetType="GroupBox">
      <Setter Property="Padding" Value="16,14"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="GroupBox">
            <Grid>
              <Border CornerRadius="10" Background="White" BorderBrush="#E2E8F0" BorderThickness="1">
                <Border.Effect><DropShadowEffect BlurRadius="16" ShadowDepth="2" Direction="270" Opacity="0.07" Color="#0F172A"/></Border.Effect>
              </Border>
              <DockPanel Margin="{TemplateBinding Padding}">
                <ContentPresenter x:Name="Hd" DockPanel.Dock="Top" ContentSource="Header" Margin="0,0,0,10"
                                  TextElement.FontSize="16" TextElement.FontWeight="SemiBold" TextElement.Foreground="#0F172A"/>
                <ContentPresenter/>
              </DockPanel>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="Header" Value="{x:Null}"><Setter TargetName="Hd" Property="Visibility" Value="Collapsed"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="TabControl">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabControl">
            <DockPanel>
              <Border DockPanel.Dock="Top" Background="#EEF2F7" CornerRadius="8" Padding="3" Margin="0,0,0,8">
                <UniformGrid IsItemsHost="True" Rows="1"/>
              </Border>
              <ContentPresenter x:Name="PART_SelectedContentHost" ContentSource="SelectedContent"/>
            </DockPanel>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="TabItem">
      <Setter Property="Foreground" Value="#64748B"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabItem">
            <Border x:Name="Bd" CornerRadius="6" Padding="10,7" Background="Transparent">
              <ContentPresenter ContentSource="Header" HorizontalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="#1E293B"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="White"/>
                <Setter Property="Foreground" Value="#1D4ED8"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ListBox">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Foreground" Value="#1E293B"/>
      <Setter Property="Margin" Value="0,1"/>
      <Setter Property="Padding" Value="8,5"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="Bd" CornerRadius="6" Background="Transparent" BorderBrush="Transparent" BorderThickness="3,0,0,0" Padding="{TemplateBinding Padding}">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F1F5F9"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="#DBEAFE"/>
                <Setter TargetName="Bd" Property="BorderBrush" Value="#2563EB"/>
                <Setter Property="Foreground" Value="#1E3A8A"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="DataGrid">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#E2E8F0"/>
      <Setter Property="RowBackground" Value="White"/>
      <Setter Property="AlternatingRowBackground" Value="#F8FAFC"/>
      <Setter Property="HorizontalGridLinesBrush" Value="#EEF2F7"/>
      <Setter Property="VerticalGridLinesBrush" Value="#EEF2F7"/>
      <Setter Property="MinRowHeight" Value="28"/>
    </Style>
    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background" Value="#F1F5F9"/>
      <Setter Property="Foreground" Value="#475569"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="8,7"/>
      <Setter Property="BorderBrush" Value="#E2E8F0"/>
      <Setter Property="BorderThickness" Value="0,0,1,1"/>
    </Style>
    <Style TargetType="DataGridCell">
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding" Value="6,4"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="DataGridCell">
            <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="#DBEAFE"/><Setter Property="Foreground" Value="#0F172A"/></Trigger>
      </Style.Triggers>
    </Style>

    <Style x:Key="Lbl" TargetType="TextBlock">
      <Setter Property="Margin" Value="0,10,0,4"/>
      <Setter Property="Foreground" Value="#334155"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize" Value="12.5"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="Foreground" Value="#64748B"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
"@
# the navy gradient used by every header bar
$UiHeaderBrush = '<LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#0F172A" Offset="0"/><GradientStop Color="#1E3A8A" Offset="1"/></LinearGradientBrush>'

# ---------------- window ----------------
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Exam Room Builder" Width="1320" Height="860" MinWidth="1180" MinHeight="680"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Background="#F1F5F9" Foreground="#0F172A">
  <Window.Resources>
$UiStyles
  </Window.Resources>
  <DockPanel>
    <Border DockPanel.Dock="Top" Padding="18,12">
      <Border.Background>$UiHeaderBrush</Border.Background>
      <DockPanel>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,24,0">
          <Border Width="38" Height="38" CornerRadius="9" Background="#2563EB" Margin="0,0,12,0">
            <TextBlock Text="&#xE7BE;" FontFamily="Segoe MDL2 Assets" FontSize="20" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="Exam Room Builder" Foreground="White" FontSize="17" FontWeight="SemiBold"/>
            <TextBlock Text="Create &#183; Print &#183; Run &#183; Evaluate" Foreground="#93C5FD" FontSize="12"/>
          </StackPanel>
        </StackPanel>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="btnNew" Style="{StaticResource Ghost}" Tag="&#xE710;" Content="New" ToolTip="Start a new exam"/>
          <Button x:Name="btnOpen" Style="{StaticResource Ghost}" Tag="&#xE838;" Content="Open" ToolTip="Open a saved exam (.exam.json)"/>
          <Button x:Name="btnSave" Style="{StaticResource Ghost}" Tag="&#xE74E;" Content="Save" ToolTip="Save this exam"/>
          <Button x:Name="btnSaveAs" Style="{StaticResource Ghost}" Tag="&#xE792;" Content="Save as" ToolTip="Save this exam under a new name"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
          <Button x:Name="btnEvaluate" Style="{StaticResource Violet}" Tag="&#xE73E;" Content="Evaluate submissions" ToolTip="Open the students' sealed submissions and mark them"/>
          <Button x:Name="btnPaper" Style="{StaticResource Warn}" Tag="&#xE749;" Content="Question paper" ToolTip="Generate the question paper (faculty + student version, .docx and PDF)"/>
          <Button x:Name="btnGenerate" Style="{StaticResource Success}" Tag="&#xE8F4;" Content="Generate exam room" Margin="0" ToolTip="Create the student exam room and the faculty folder"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E8F0" BorderThickness="0,1,0,0" Padding="18,7">
      <TextBlock x:Name="txtStatus" Text="Ready." Foreground="#475569"/>
    </Border>
    <Grid Margin="16">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="390"/>
        <ColumnDefinition Width="16"/>
        <ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>

      <Grid Grid.Column="0">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto" MaxHeight="450"/>
          <RowDefinition Height="14"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <GroupBox Grid.Row="0" Padding="12">
        <TabControl>
          <TabItem x:Name="tabRoom" Header="Exam room">
            <StackPanel Margin="2,0,2,2">
              <TextBlock Style="{StaticResource Lbl}" Text="Exam title *  (shown in the student room)" Margin="0,2,0,4"/>
              <TextBox x:Name="txtTitle"/>
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0">
                  <TextBlock Style="{StaticResource Lbl}" Text="Subject code"/>
                  <TextBox x:Name="txtSubject"/>
                </StackPanel>
                <StackPanel Grid.Column="2">
                  <TextBlock Style="{StaticResource Lbl}" Text="Lock after"/>
                  <StackPanel Orientation="Horizontal">
                    <ComboBox x:Name="cmbExits" Width="64" ToolTip="Quick exits allowed before the exam locks. Staying away about 0.75 s always locks."/>
                    <TextBlock Text="  window exit(s)" VerticalAlignment="Center" Foreground="#475569"/>
                  </StackPanel>
                  <CheckBox x:Name="chkStartCode" Margin="0,6,0,0" Content="Start code" ToolTip="Encrypt the questions: students can only read them after you announce the exam start code in the hall (the code is shown when you generate the room)."/>
                </StackPanel>
              </Grid>
              <TextBlock Style="{StaticResource Lbl}" Text="Department (shown in the room)"/>
              <TextBox x:Name="txtInstitution"/>
              <TextBlock Style="{StaticResource Lbl}" Text="Faculty password * (unlock + evaluate)"/>
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <PasswordBox x:Name="pwd1" Grid.Column="0" ToolTip="Password"/>
                <PasswordBox x:Name="pwd2" Grid.Column="2" ToolTip="Type it again"/>
              </Grid>
              <TextBlock x:Name="lblPwd" Style="{StaticResource Hint}" Margin="0,4,0,0"/>
              <TextBlock Style="{StaticResource Lbl}" Text="Exam code  (optional - locks the whole room)" Margin="0,10,0,4"/>
              <TextBox x:Name="txtRoomCode" ToolTip="Students type this code to OPEN the exam room."/>
              <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,0" TextWrapping="Wrap" Text="Students type this to OPEN the room. exam.json and ExamRoom.ps1 are encrypted into room.sealed - they cannot be read or edited without it. Leave blank for a normal (unlocked) room. When set, you do NOT need the Start code."/>
            </StackPanel>
          </TabItem>
          <TabItem x:Name="tabPaper" Header="Question paper">
            <ScrollViewer VerticalScrollBarVisibility="Auto" MaxHeight="360">
              <StackPanel Margin="2,0,12,2">
                <TextBlock Style="{StaticResource Lbl}" Text="University" Margin="0,2,0,4"/>
                <TextBox x:Name="txtUniversity"/>
                <TextBlock Style="{StaticResource Lbl}" Text="Institute"/>
                <TextBox x:Name="txtInstitute"/>
                <TextBlock Style="{StaticResource Lbl}" Text="Examination  (e.g. B.Tech- Sessional Examination-1 Winter-2026)"/>
                <TextBox x:Name="txtExamName"/>
                <TextBlock Style="{StaticResource Lbl}" Text="Subject name  (subject code is on the Exam room tab)"/>
                <TextBox x:Name="txtSubjectName"/>
                <Grid>
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="70"/><ColumnDefinition Width="8"/><ColumnDefinition Width="50"/></Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0"><TextBlock Style="{StaticResource Lbl}" Text="Date  (dd-mm-yyyy)"/>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <TextBox x:Name="txtDate"/>
                      <Button x:Name="btnDate" Grid.Column="1" Margin="6,0,0,0" Padding="10,0" VerticalAlignment="Stretch" ToolTip="Pick the date from a calendar">
                        <TextBlock Text="&#xE787;" FontFamily="Segoe MDL2 Assets" FontWeight="Normal" FontSize="15"/>
                      </Button>
                      <Popup x:Name="popDate" PlacementTarget="{Binding ElementName=txtDate}" Placement="Bottom" StaysOpen="False" AllowsTransparency="True" PopupAnimation="Fade">
                        <Border Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="8" Padding="6" Margin="0,4,8,8">
                          <Border.Effect><DropShadowEffect BlurRadius="14" ShadowDepth="2" Opacity="0.18"/></Border.Effect>
                          <StackPanel>
                            <Calendar x:Name="calDate" FirstDayOfWeek="Monday" IsTodayHighlighted="True"/>
                            <Button x:Name="btnDateToday" Content="Today" HorizontalAlignment="Center" Margin="0,4,0,2" Padding="14,4"/>
                          </StackPanel>
                        </Border>
                      </Popup>
                    </Grid>
                  </StackPanel>
                  <StackPanel Grid.Column="2"><TextBlock Style="{StaticResource Lbl}" Text="Semester"/><TextBox x:Name="txtSemester"/></StackPanel>
                  <StackPanel Grid.Column="4"><TextBlock Style="{StaticResource Lbl}" Text="Set"/><TextBox x:Name="txtSet"/></StackPanel>
                </Grid>
                <TextBlock Style="{StaticResource Lbl}" Text="Time  (e.g. 10:30 AM to 1:00 PM)"/>
                <Grid>
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                  <TextBox x:Name="txtTime"/>
                  <Button x:Name="btnTime" Grid.Column="1" Margin="6,0,0,0" Padding="10,0" VerticalAlignment="Stretch" ToolTip="Pick the start and end time">
                    <TextBlock Text="&#xE823;" FontFamily="Segoe MDL2 Assets" FontWeight="Normal" FontSize="15"/>
                  </Button>
                  <Popup x:Name="popTime" PlacementTarget="{Binding ElementName=txtTime}" Placement="Bottom" StaysOpen="False" AllowsTransparency="True" PopupAnimation="Fade">
                    <Border Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="8" Padding="14,10,14,12" Margin="0,4,8,8">
                      <Border.Effect><DropShadowEffect BlurRadius="14" ShadowDepth="2" Opacity="0.18"/></Border.Effect>
                      <StackPanel Width="250">
                        <TextBlock Text="Start" FontWeight="SemiBold" Foreground="#334155" Margin="0,0,0,4"/>
                        <StackPanel Orientation="Horizontal">
                          <ComboBox x:Name="tmFromH" Width="62"/><TextBlock Text=":" FontWeight="Bold" VerticalAlignment="Center" Margin="5,0"/>
                          <ComboBox x:Name="tmFromM" Width="62"/><ComboBox x:Name="tmFromAP" Width="70" Margin="8,0,0,0"/>
                        </StackPanel>
                        <TextBlock Text="Duration" FontWeight="SemiBold" Foreground="#334155" Margin="0,10,0,4"/>
                        <WrapPanel>
                          <Button x:Name="tmD60" Content="1 h" Padding="9,3" Margin="0,0,6,0" FontSize="12"/>
                          <Button x:Name="tmD90" Content="1 h 30" Padding="9,3" Margin="0,0,6,0" FontSize="12"/>
                          <Button x:Name="tmD120" Content="2 h" Padding="9,3" Margin="0,0,6,0" FontSize="12"/>
                          <Button x:Name="tmD180" Content="3 h" Padding="9,3" Margin="0" FontSize="12"/>
                        </WrapPanel>
                        <TextBlock Text="End" FontWeight="SemiBold" Foreground="#334155" Margin="0,10,0,4"/>
                        <StackPanel Orientation="Horizontal">
                          <ComboBox x:Name="tmToH" Width="62"/><TextBlock Text=":" FontWeight="Bold" VerticalAlignment="Center" Margin="5,0"/>
                          <ComboBox x:Name="tmToM" Width="62"/><ComboBox x:Name="tmToAP" Width="70" Margin="8,0,0,0"/>
                        </StackPanel>
                        <Border Background="#F1F5F9" CornerRadius="6" Padding="8,6" Margin="0,12,0,0">
                          <TextBlock x:Name="tmPreview" TextWrapping="Wrap" Foreground="#0F172A" FontWeight="SemiBold"/>
                        </Border>
                        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
                          <Button x:Name="tmCancel" Content="Cancel" Padding="12,4"/>
                          <Button x:Name="tmOk" Style="{StaticResource Primary}" Content="Set time" Padding="12,4" Margin="0"/>
                        </StackPanel>
                      </StackPanel>
                    </Border>
                  </Popup>
                </Grid>
                <TextBlock Style="{StaticResource Lbl}" Text="Instructions  (one per line)"/>
                <TextBox x:Name="txtInstructions" AcceptsReturn="True" TextWrapping="Wrap" Height="64" VerticalScrollBarVisibility="Auto"/>
                <TextBlock Style="{StaticResource Lbl}" Text="Bloom % weightage as per syllabus  (R  U  A  N  E  C)"/>
                <UniformGrid Columns="6">
                  <TextBox x:Name="wb0" Margin="0,0,4,0"/><TextBox x:Name="wb1" Margin="0,0,4,0"/><TextBox x:Name="wb2" Margin="0,0,4,0"/>
                  <TextBox x:Name="wb3" Margin="0,0,4,0"/><TextBox x:Name="wb4" Margin="0,0,4,0"/><TextBox x:Name="wb5"/>
                </UniformGrid>
                <StackPanel Orientation="Horizontal" Margin="0,8,0,0">
                  <TextBlock Text="Course outcomes on the paper: CO1 to CO  " VerticalAlignment="Center" Foreground="#475569"/>
                  <ComboBox x:Name="cmbCOCount" Width="64"/>
                </StackPanel>
              </StackPanel>
            </ScrollViewer>
          </TabItem>
        </TabControl>
        </GroupBox>
        <GroupBox Header="Questions" Grid.Row="2">
          <DockPanel>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
              <Button x:Name="btnAddMain" Style="{StaticResource Primary}" Tag="&#xE710;" Content="Main question (Q)" Margin="0,4,8,0"/>
              <Button x:Name="btnAddSub" Tag="&#xE710;" Content="Sub-part" Margin="0,4,8,0"/>
              <Button x:Name="btnRemoveQ" Tag="&#xE74D;" Content="Remove" Margin="0,4,8,0" Foreground="#B91C1C"/>
              <Button x:Name="btnUpQ" Tag="&#xE74A;" Content="Up" Margin="0,4,8,0" ToolTip="Move up"/>
              <Button x:Name="btnDownQ" Tag="&#xE74B;" Content="Down" Margin="0,4,0,0" ToolTip="Move down"/>
            </WrapPanel>
            <Border DockPanel.Dock="Bottom" Margin="0,8,0,0" Background="#EFF6FF" CornerRadius="6" Padding="10,7">
              <TextBlock x:Name="lblTotal" FontWeight="SemiBold" Foreground="#1E40AF" TextWrapping="Wrap"/>
            </Border>
            <ListBox x:Name="lstQuestions"/>
          </DockPanel>
        </GroupBox>
      </Grid>

      <GroupBox x:Name="grpQuestion" Grid.Column="2" Header="Question">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="2*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="3*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="2*"/>
          </Grid.RowDefinitions>
          <Grid Grid.Row="0">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <TextBlock Style="{StaticResource Lbl}" Text="Short title  (optional - shown in lists; the paper prints only the question text)" Margin="0,0,0,3"/>
              <TextBox x:Name="txtQTitle"/>
            </StackPanel>
            <CheckBox x:Name="chkNewMain" Grid.Column="2" VerticalAlignment="Bottom" Margin="0,0,0,5"
                      Content="Starts a new main question (Q.x)"/>
          </Grid>
          <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="190"/><ColumnDefinition Width="10"/>
              <ColumnDefinition Width="80"/><ColumnDefinition Width="10"/>
              <ColumnDefinition Width="90"/><ColumnDefinition Width="10"/>
              <ColumnDefinition Width="140"/><ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <TextBlock Style="{StaticResource Lbl}" Text="Answer type / language"/>
              <ComboBox x:Name="cmbType"/>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <TextBlock Style="{StaticResource Lbl}" Text="Marks *"/>
              <TextBox x:Name="txtMarks"/>
            </StackPanel>
            <StackPanel Grid.Column="4">
              <TextBlock Style="{StaticResource Lbl}" Text="CO"/>
              <ComboBox x:Name="cmbCO" IsEditable="True"/>
            </StackPanel>
            <StackPanel Grid.Column="6">
              <TextBlock Style="{StaticResource Lbl}" Text="Bloom level (BL)"/>
              <ComboBox x:Name="cmbBloom"/>
            </StackPanel>
          </Grid>
          <DockPanel Grid.Row="2" Margin="0,10,0,4">
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
              <Border x:Name="imgThumbBox" Visibility="Collapsed" BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="4" Margin="0,0,8,0" Padding="1">
                <Image x:Name="imgThumb" Height="26" MaxWidth="70" Stretch="Uniform"/>
              </Border>
              <TextBlock x:Name="lblImage" VerticalAlignment="Center" Foreground="#64748B" Margin="0,0,10,0" Text="No image"/>
              <Button x:Name="btnAddImage" Tag="&#xE91B;" Content="Add image..." Padding="10,4" ToolTip="Attach a picture to this question (PNG or JPG). Students open it with I; it is printed on the question paper."/>
              <Button x:Name="btnRemoveImage" Tag="&#xE74D;" Content="Remove" Padding="10,4" Margin="0" Foreground="#B91C1C" ToolTip="Remove the picture from this question"/>
            </StackPanel>
            <TextBlock Style="{StaticResource Lbl}" Margin="0" VerticalAlignment="Center" Text="Question text *  (printed on the paper and shown to the student)"/>
          </DockPanel>
          <TextBox x:Name="txtQText" Grid.Row="3" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"/>
          <DockPanel Grid.Row="4" Margin="0,8,0,3">
            <Button x:Name="btnDefaultStarter" DockPanel.Dock="Right" Tag="&#xE943;" Content="Insert default starter code" Padding="10,4" Margin="0"/>
            <TextBlock x:Name="lblStarter" Style="{StaticResource Lbl}" Margin="0" VerticalAlignment="Center" Text="Starter code  (the student's answer file starts with this)"/>
          </DockPanel>
          <Grid Grid.Row="5">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition x:Name="colSetupGap" Width="0"/><ColumnDefinition x:Name="colSetup" Width="0"/></Grid.ColumnDefinitions>
            <TextBox x:Name="txtStarter" Grid.Column="0" AcceptsReturn="True" AcceptsTab="True" FontFamily="Consolas" FontSize="13"
                     HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" Background="#F8FAFC"/>
            <Grid x:Name="pnlSetup" Grid.Column="2" Visibility="Collapsed">
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
              <TextBlock Grid.Row="0" Style="{StaticResource Hint}" Margin="0,0,0,3" TextWrapping="Wrap"
                         Text="Tables + sample data  (CREATE TABLE / INSERT - loaded before the student's SQL every time it runs; not shown to the student, so describe the tables in the question text)"/>
              <TextBox x:Name="txtSetup" Grid.Row="1" AcceptsReturn="True" AcceptsTab="True" FontFamily="Consolas" FontSize="13"
                       HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" Background="#FFFBEB"/>
              <TextBlock Grid.Row="2" Style="{StaticResource Hint}" Margin="0,6,0,3" TextWrapping="Wrap"
                         Text="Correct answer  (your SQL - the student's result is compared with this one's; stays in YOUR exam file only)"/>
              <TextBox x:Name="txtAnswer" Grid.Row="3" AcceptsReturn="True" AcceptsTab="True" FontFamily="Consolas" FontSize="13"
                       HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" Background="#F0FDF4"/>
            </Grid>
          </Grid>
          <StackPanel Grid.Row="6" Margin="0,8,0,3">
            <TextBlock Style="{StaticResource Lbl}" Margin="0" Text="Test cases  (optional - for auto-grading)"/>
            <TextBlock x:Name="lblTests" Style="{StaticResource Hint}"/>
          </StackPanel>
          <DataGrid x:Name="dgTests" Grid.Row="7" AutoGenerateColumns="False" CanUserAddRows="True" CanUserDeleteRows="True"
                    HeadersVisibility="All" RowHeaderWidth="18" GridLinesVisibility="Horizontal">
            <DataGrid.Columns>
              <DataGridTemplateColumn Header="Input (what the program reads)" Width="*">
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate><TextBlock Text="{Binding Input}" FontFamily="Consolas" TextWrapping="Wrap" Margin="3,2"/></DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
                <DataGridTemplateColumn.CellEditingTemplate>
                  <DataTemplate><TextBox Style="{x:Null}" BorderThickness="0" Text="{Binding Input, UpdateSourceTrigger=PropertyChanged}" AcceptsReturn="True" FontFamily="Consolas" TextWrapping="Wrap"/></DataTemplate>
                </DataGridTemplateColumn.CellEditingTemplate>
              </DataGridTemplateColumn>
              <DataGridTemplateColumn Header="Expected output (what it must print)" Width="*">
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate><TextBlock Text="{Binding Expected}" FontFamily="Consolas" TextWrapping="Wrap" Margin="3,2"/></DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
                <DataGridTemplateColumn.CellEditingTemplate>
                  <DataTemplate><TextBox Style="{x:Null}" BorderThickness="0" Text="{Binding Expected, UpdateSourceTrigger=PropertyChanged}" AcceptsReturn="True" FontFamily="Consolas" TextWrapping="Wrap"/></DataTemplate>
                </DataGridTemplateColumn.CellEditingTemplate>
              </DataGridTemplateColumn>
            </DataGrid.Columns>
          </DataGrid>
        </Grid>
      </GroupBox>
    </Grid>
  </DockPanel>
</Window>
"@

$window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xaml))
foreach ($n in @("btnNew","btnOpen","btnSave","btnSaveAs","btnEvaluate","btnGenerate","btnPaper","txtStatus","txtTitle","txtSubject","cmbExits","chkStartCode",
                 "txtInstitution","pwd1","pwd2","lblPwd","txtRoomCode","txtUniversity","txtInstitute","txtExamName","txtSubjectName","txtDate","btnDate","popDate","calDate","btnDateToday",
                 "txtSemester","txtSet","txtTime","btnTime","popTime","tmFromH","tmFromM","tmFromAP","tmToH","tmToM","tmToAP",
                 "tmD60","tmD90","tmD120","tmD180","tmPreview","tmCancel","tmOk","txtInstructions","wb0","wb1","wb2","wb3","wb4","wb5","cmbCOCount",
                 "tabRoom","tabPaper","btnAddMain","btnAddSub","btnRemoveQ","btnUpQ","btnDownQ","lblTotal",
                 "lstQuestions","grpQuestion","txtQTitle","chkNewMain","cmbType","txtMarks","cmbCO","cmbBloom","txtQText",
                 "btnDefaultStarter","lblStarter","txtStarter","lblTests","dgTests","pnlSetup","txtSetup","txtAnswer","colSetup","colSetupGap",
                 "btnAddImage","btnRemoveImage","lblImage","imgThumb","imgThumbBox")) {
    Set-Variable -Name $n -Value $window.FindName($n) -Scope Script
}
$WbBoxes = @($wb0, $wb1, $wb2, $wb3, $wb4, $wb5)
# the app's own icon (title bar + taskbar) when it is available next to this script
$IconPath = Join-Path $AppDir "ExamRoomBuilder.ico"
if (-not (Test-Path -LiteralPath $IconPath)) { $IconPath = Join-Path $AppDir "launcher\ExamRoomBuilder.ico" }
if (Test-Path -LiteralPath $IconPath) { try { $window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Uri $IconPath)) } catch { } }
foreach ($i in 1..5) { [void]$cmbExits.Items.Add([string]$i) }
foreach ($i in 1..10) { [void]$cmbCOCount.Items.Add([string]$i) }
foreach ($t in $TypeNames) { [void]$cmbType.Items.Add($t) }
for ($i = 0; $i -lt 6; $i++) { [void]$cmbBloom.Items.Add($BloomCodes[$i] + " - " + $BloomLevels[$i]) }
function Fill-COItems { $cur = $cmbCO.Text; $cmbCO.Items.Clear(); for ($i = 1; $i -le [Math]::Max(1, [int]$script:Exam.COCount); $i++) { [void]$cmbCO.Items.Add("CO$i") }; $cmbCO.Text = $cur }

# ---------------- state ----------------
$script:Exam        = New-ExamModel
$script:CurIndex    = -1
$script:Loading     = $false
$script:Dirty       = $false
$script:ProjectPath = $null
$script:LastOutDir  = $null

function Set-Status([string]$s) { $txtStatus.Text = $s }
function Update-WindowTitle {
    $name = "New exam"
    if ($script:ProjectPath) { $name = Split-Path $script:ProjectPath -Leaf }
    $star = ""; if ($script:Dirty) { $star = " *" }
    $window.Title = "$AppName - $name$star"
}
function Mark-Dirty { if ($script:Loading) { return }; if (-not $script:Dirty) { $script:Dirty = $true; Update-WindowTitle } }

# ---- question images (stored inside the exam as base64; PNG or JPG only) ----
$MaxImageBytes = 4MB
function Get-ImageKind([byte[]]$b) {
    if ($b.Length -gt 8 -and $b[0] -eq 0x89 -and $b[1] -eq 0x50 -and $b[2] -eq 0x4E -and $b[3] -eq 0x47) { return "png" }
    if ($b.Length -gt 3 -and $b[0] -eq 0xFF -and $b[1] -eq 0xD8 -and $b[2] -eq 0xFF) { return "jpeg" }
    return ""
}
function New-BitmapFromBytes([byte[]]$b, [int]$decodeWidth = 0) {
    $ms = New-Object System.IO.MemoryStream(, $b)
    $bmp = New-Object System.Windows.Media.Imaging.BitmapImage
    $bmp.BeginInit(); $bmp.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    if ($decodeWidth -gt 0) { $bmp.DecodePixelWidth = $decodeWidth }
    $bmp.StreamSource = $ms; $bmp.EndInit(); $bmp.Freeze(); $ms.Dispose()
    return $bmp
}
function Update-ImageInfo($q) {
    if ($q -and $q.Image) {
        try {
            $b = [Convert]::FromBase64String($q.Image)
            $full = New-BitmapFromBytes $b
            $lblImage.Text = ("{0}  ({1}x{2}, {3} KB)" -f $q.ImageName, $full.PixelWidth, $full.PixelHeight, [Math]::Ceiling($b.Length / 1KB))
            $imgThumb.Source = New-BitmapFromBytes $b 140
            $imgThumbBox.Visibility = "Visible"
        } catch { $lblImage.Text = "Image could not be read"; $imgThumbBox.Visibility = "Collapsed" }
        $btnRemoveImage.IsEnabled = $true
    } else {
        $lblImage.Text = "No image"; $imgThumb.Source = $null; $imgThumbBox.Visibility = "Collapsed"
        $btnRemoveImage.IsEnabled = $false
    }
}

function Update-PwdLabel {
    if ($script:Exam.PasswordHash) { $lblPwd.Text = "A password is set. Type a new one in both boxes only if you want to change it." }
    else { $lblPwd.Text = "No password set yet. Type it in both boxes (at least 6 characters). Only a fingerprint of it is stored." }
}

function Format-QItem([int]$i, $labels) {
    $q = $script:Exam.Questions[$i]
    $tn = $TypeNames[[Math]::Max(0, [Array]::IndexOf($TypeCodes, $q.Type))] -replace ' \(text answer\)', ''
    $indent = ""; if (-not ($i -eq 0 -or $q.NewMain)) { $indent = "      " }
    $img = ""; if ($q.Image) { $img = "   [image]" }
    return ("{0}{1}  {2}   -  {3}, {4} marks{5}" -f $indent, $labels[$i], (Get-QShortTitle $q 40), $tn, $q.Marks, $img)
}
function Update-Total {
    $sum = 0; $bad = $false
    foreach ($q in $script:Exam.Questions) { $mk = 0; if ([int]::TryParse([string]$q.Marks, [ref]$mk)) { $sum += $mk } else { $bad = $true } }
    $mains = (Get-MainGroups).Count
    $txt = "{0} main question(s), {1} part(s), {2} marks in total" -f $mains, $script:Exam.Questions.Count, $sum
    if ($bad) { $txt += "  (some marks are not numbers)" }
    $lblTotal.Text = $txt
}

# ---- copy between the screen and the model ----
function Save-CurrentQuestion {
    if ($script:Loading) { return }
    $i = $script:CurIndex
    if ($i -lt 0 -or $i -ge $script:Exam.Questions.Count) { return }
    try { [void]$dgTests.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) } catch { }
    $q = $script:Exam.Questions[$i]
    $q.Title   = $txtQTitle.Text.Trim()
    $q.Text    = $txtQText.Text
    if ($cmbType.SelectedIndex -ge 0) { $q.Type = $TypeCodes[$cmbType.SelectedIndex] }
    $q.Marks   = $txtMarks.Text.Trim()
    $q.CO      = $cmbCO.Text.Trim()
    if ($cmbBloom.SelectedIndex -ge 0) { $q.Bloom = $BloomLevels[$cmbBloom.SelectedIndex] }
    $q.Starter = $txtStarter.Text
    $q.Setup   = $txtSetup.Text
    $q.Answer  = $txtAnswer.Text
    $q.NewMain = ($i -eq 0) -or [bool]$chkNewMain.IsChecked
}
function Update-TypeDependent([string]$type) {
    $isText = ($type -eq "text")
    $dgTests.IsEnabled = -not $isText
    $btnDefaultStarter.IsEnabled = -not $isText
    # SQL: the tables + sample data box next to the starter, and test columns that say what they mean for SQL
    $isSql = ($type -eq "sql" -or $type -eq "oracle")
    if ($isSql) { $pnlSetup.Visibility = "Visible"; $colSetupGap.Width = New-Object System.Windows.GridLength 10; $colSetup.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) }
    else { $pnlSetup.Visibility = "Collapsed"; $colSetupGap.Width = New-Object System.Windows.GridLength 0; $colSetup.Width = New-Object System.Windows.GridLength 0 }
    if ($isSql) { $dgTests.Columns[0].Header = "Check query (runs after the student's SQL)"; $dgTests.Columns[1].Header = "Expected output (empty = from your correct answer)" }
    else { $dgTests.Columns[0].Header = "Input (what the program reads)"; $dgTests.Columns[1].Header = "Expected output (what it must print)" }
    if ($isText) {
        $lblTests.Text = "Theory questions are marked by hand - test cases are not used."
        $lblStarter.Text = "Answer template  (optional - e.g. headings the student fills in)"
    } elseif ($isSql) {
        $lblTests.Text = "Write your correct answer on the right: with no rows here, the student's output is compared with your answer's output on a fresh copy of the tables. Add rows to check more: each row runs your check query after the student's SQL (e.g.  SELECT COUNT(*) FROM patient  for an INSERT question). Leave 'Expected output' empty to take it from your correct answer. Test cases never reach the students."
        $lblStarter.Text = "Starter  (the student's answer file starts with this)"
    } else {
        $lblTests.Text = "Each row: the input the program reads, and the output it must print. Double-click a cell to edit (Enter adds a new line). Test cases stay in YOUR exam file - they are never copied into the student room or the question paper."
        if ($type -eq "java") { $lblStarter.Text = "Starter code  (must contain  public class Name  - the file is named after it)" }
        elseif ($type -eq "pyjava") { $lblStarter.Text = "Starter code is added automatically - the student picks Python or Java in the exam, and gets a ready Java class shell or a blank Python file. (Anything typed here is ignored.)" }
        else { $lblStarter.Text = "Starter code  (the student's answer file starts with this)" }
    }
}
function Load-Question([int]$i) {
    $script:Loading = $true
    try {
        if ($i -lt 0 -or $i -ge $script:Exam.Questions.Count) {
            $grpQuestion.IsEnabled = $false; $grpQuestion.Header = "Question  (add a question on the left)"
            $txtQTitle.Text = ""; $txtQText.Text = ""; $txtMarks.Text = ""; $cmbCO.Text = ""; $cmbBloom.SelectedIndex = -1; $txtStarter.Text = ""; $txtSetup.Text = ""; $txtAnswer.Text = ""
            $cmbType.SelectedIndex = -1; $dgTests.ItemsSource = $null; $chkNewMain.IsChecked = $false
            Update-ImageInfo $null
        } else {
            $q = $script:Exam.Questions[$i]
            $labels = Get-QLabels
            $grpQuestion.IsEnabled = $true; $grpQuestion.Header = ("Question " + $labels[$i])
            $txtQTitle.Text = $q.Title; $txtQText.Text = $q.Text; $txtMarks.Text = [string]$q.Marks; $cmbCO.Text = $q.CO
            $cmbBloom.SelectedIndex = Get-BloomIndex $q.Bloom
            $txtStarter.Text = $q.Starter
            $txtSetup.Text = [string]$q.Setup; $txtAnswer.Text = [string]$q.Answer
            $cmbType.SelectedIndex = [Math]::Max(0, [Array]::IndexOf($TypeCodes, $q.Type))
            $dgTests.ItemsSource = $q.Tests
            $chkNewMain.IsChecked = ($i -eq 0) -or [bool]$q.NewMain
            $chkNewMain.IsEnabled = ($i -ne 0)
            Update-ImageInfo $q
            Update-TypeDependent $q.Type
        }
    } finally { $script:Loading = $false }
}
function Refresh-List([int]$select) {
    $script:Loading = $true
    try {
        $lstQuestions.Items.Clear()
        $labels = Get-QLabels
        for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
            $item = New-Object System.Windows.Controls.ListBoxItem
            $item.Content = Format-QItem $i $labels
            $item.Padding = New-Object System.Windows.Thickness(10, 7, 10, 7)
            if ($i -eq 0 -or $script:Exam.Questions[$i].NewMain) { $item.FontWeight = [System.Windows.FontWeights]::SemiBold }
            [void]$lstQuestions.Items.Add($item)
        }
        if ($select -ge $script:Exam.Questions.Count) { $select = $script:Exam.Questions.Count - 1 }
        $lstQuestions.SelectedIndex = $select
        $script:CurIndex = $select
    } finally { $script:Loading = $false }
    Load-Question $script:CurIndex
    Update-Total
}
function Refresh-AllItems {
    $labels = Get-QLabels
    for ($i = 0; $i -lt $lstQuestions.Items.Count; $i++) {
        $lstQuestions.Items[$i].Content = Format-QItem $i $labels
        if ($i -eq 0 -or $script:Exam.Questions[$i].NewMain) { $lstQuestions.Items[$i].FontWeight = [System.Windows.FontWeights]::SemiBold }
        else { $lstQuestions.Items[$i].FontWeight = [System.Windows.FontWeights]::Normal }
    }
    if ($script:CurIndex -ge 0) { $grpQuestion.Header = ("Question " + $labels[$script:CurIndex]) }
    Update-Total
}

# ---- whole exam <-> screen ----
function Show-Exam {
    $script:Loading = $true
    try {
        $e = $script:Exam
        $txtTitle.Text = $e.Title; $txtSubject.Text = $e.SubjectCode; $txtInstitution.Text = $e.Institution
        $cmbExits.SelectedIndex = [Math]::Min(4, [Math]::Max(0, [int]$e.MaxExits - 1))
        $chkStartCode.IsChecked = [bool]$e.UseStartCode
        $pwd1.Password = ""; $pwd2.Password = ""; $txtRoomCode.Text = ""
        $txtUniversity.Text = $e.University; $txtInstitute.Text = $e.Institute; $txtExamName.Text = $e.ExamName
        $txtSubjectName.Text = $e.SubjectName; $txtDate.Text = $e.Date; $txtSemester.Text = $e.Semester
        $txtTime.Text = $e.Time; $txtSet.Text = $e.SetName; $txtInstructions.Text = $e.Instructions
        for ($i = 0; $i -lt 6; $i++) { $WbBoxes[$i].Text = [string]$e.BloomWeightage[$i] }
        $cmbCOCount.SelectedIndex = [Math]::Min(9, [Math]::Max(0, [int]$e.COCount - 1))
        Fill-COItems
    } finally { $script:Loading = $false }
    Update-PwdLabel
    $script:CurIndex = -1
    Refresh-List 0
    $script:Dirty = $false; Update-WindowTitle
}
function Read-ExamDetails {
    $e = $script:Exam
    $e.Title = $txtTitle.Text.Trim(); $e.SubjectCode = $txtSubject.Text.Trim(); $e.Institution = $txtInstitution.Text.Trim()
    $e.MaxExits = [int]$cmbExits.SelectedIndex + 1
    $e.UseStartCode = [bool]$chkStartCode.IsChecked
    $e.University = $txtUniversity.Text.Trim(); $e.Institute = $txtInstitute.Text.Trim(); $e.ExamName = $txtExamName.Text.Trim()
    $e.SubjectName = $txtSubjectName.Text.Trim(); $e.Date = $txtDate.Text.Trim(); $e.Semester = $txtSemester.Text.Trim()
    $e.Time = $txtTime.Text.Trim(); $e.SetName = $txtSet.Text.Trim(); $e.Instructions = $txtInstructions.Text
    $w = @(); for ($i = 0; $i -lt 6; $i++) { $v = 0; [void][int]::TryParse($WbBoxes[$i].Text.Trim().TrimEnd('%'), [ref]$v); $w += $v }
    $e.BloomWeightage = $w
    $e.COCount = [int]$cmbCOCount.SelectedIndex + 1
}
# Small modal window asking for a password. Returns the text, or $null if cancelled.
function Ask-Password([string]$message) {
    [xml]$px = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Faculty password" SizeToContent="Height" Width="460" ResizeMode="NoResize" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="13" Background="White" Foreground="#0F172A" ShowInTaskbar="False">
  <Window.Resources>
$UiStyles
  </Window.Resources>
  <StackPanel>
    <Border Padding="20,14">
      <Border.Background>$UiHeaderBrush</Border.Background>
      <StackPanel Orientation="Horizontal">
        <TextBlock Text="&#xE72E;" FontFamily="Segoe MDL2 Assets" FontSize="18" Foreground="#93C5FD" VerticalAlignment="Center" Margin="0,0,12,0"/>
        <TextBlock Text="Faculty password" FontSize="16" FontWeight="SemiBold" Foreground="White" VerticalAlignment="Center"/>
      </StackPanel>
    </Border>
    <StackPanel Margin="20,16,20,18">
      <TextBlock x:Name="pMsg" TextWrapping="Wrap" Margin="0,0,0,12" Foreground="#334155"/>
      <PasswordBox x:Name="pBox" Padding="8,7"/>
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">
        <Button x:Name="pCancel" Content="Cancel" Width="90" IsCancel="True"/>
        <Button x:Name="pOk" Style="{StaticResource Primary}" Content="OK" Width="90" IsDefault="True" Margin="0"/>
      </StackPanel>
    </StackPanel>
  </StackPanel>
</Window>
"@
    $pw = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $px))
    $owner = $window; if ($script:EvWin -and $script:EvWin.IsVisible) { $owner = $script:EvWin }
    if ($owner -and $owner.IsVisible) { $pw.Owner = $owner } else { $pw.WindowStartupLocation = "CenterScreen" }
    $pw.FindName("pMsg").Text = $message
    $box = $pw.FindName("pBox")
    $result = @{ Value = $null }        # shared object: $script: inside GetNewClosure() would point elsewhere
    $pw.FindName("pOk").Add_Click({ $result.Value = $box.Password; $pw.DialogResult = $true }.GetNewClosure())
    $pw.Add_ContentRendered({ [void]$box.Focus() }.GetNewClosure())
    [void]$pw.ShowDialog()
    return $result.Value
}
# Ask for the faculty password (checked against the stored fingerprint). Returns it, or $null.
function Get-FacultyPassword([string]$why) {
    for ($try = 1; $try -le 3; $try++) {
        $msg = $why; if ($try -gt 1) { $msg = "Wrong password - try again (check Caps Lock).`r`n`r`n" + $why }
        $p = Ask-Password $msg
        if ($null -eq $p) { return $null }
        if ((Get-Sha256 $p.Trim()) -eq $script:Exam.PasswordHash) { return $p.Trim() }
    }
    [void](Show-Msg "Wrong password three times." "Warning")
    return $null
}
# Make sure the exam has its key pair (needs the faculty password the first time).
function Ensure-ExamKeys {
    if ($script:Exam.KeyPublic -and $script:Exam.KeyPrivate) { return $true }
    $pw = Get-FacultyPassword "Type the faculty password once more. It protects the key that opens the students' sealed submissions."
    if (-not $pw) { return $false }
    New-ExamKeyPair $pw
    $script:Dirty = $true; Update-WindowTitle
    return $true
}

# Take a new password from the boxes (if typed). Returns $false if there is a problem.
function Apply-Password {
    $p1 = $pwd1.Password; $p2 = $pwd2.Password
    if (-not $p1 -and -not $p2) { return $true }
    if ($p1 -ne $p2) { [void](Show-Msg "The two password boxes do not match. Type the same password in both." "Warning"); return $false }
    if ($p1.Trim().Length -lt 6) { [void](Show-Msg "The faculty password must have at least 6 characters." "Warning"); return $false }
    if ($script:Exam.KeyPrivate -and $script:Exam.PasswordHash -and ((Get-Sha256 $p1.Trim()) -ne $script:Exam.PasswordHash)) {
        # changing the password: the key that opens sealed submissions must be re-locked with the new one
        $old = Get-FacultyPassword "You are changing the faculty password. Type the CURRENT password, so the key that opens already-sealed submissions can be moved to the new password."
        if (-not $old) { return $false }
        $priv = Unprotect-WithPassword $script:Exam.KeyPrivate $old
        if (-not $priv) { [void](Show-Msg "The stored key could not be opened - the password was not changed." "Error"); return $false }
        $script:Exam.KeyPrivate = Protect-WithPassword $priv $p1.Trim()
    }
    elseif (-not $script:Exam.KeyPublic) { New-ExamKeyPair $p1.Trim() }
    $script:Exam.PasswordHash = Get-Sha256 $p1.Trim()       # the room ignores stray spaces too
    $script:Loading = $true; $pwd1.Password = ""; $pwd2.Password = ""; $script:Loading = $false
    Update-PwdLabel
    $script:Dirty = $true; Update-WindowTitle
    return $true
}

# ---- project file (what the faculty saves: includes test cases) ----
function ConvertTo-ProjectJson {
    $qs = @()
    foreach ($q in $script:Exam.Questions) {
        $mk = 0; [void][int]::TryParse([string]$q.Marks, [ref]$mk)
        $tests = @()
        foreach ($t in $q.Tests) { if ($t.Input -or $t.Expected) { $tests += [ordered]@{ Input = [string]$t.Input; Expected = [string]$t.Expected } } }
        $qs += [ordered]@{ NewMain = [bool]$q.NewMain; Title = $q.Title; Text = $q.Text; Type = $q.Type; Marks = $mk; CO = $q.CO; Bloom = $q.Bloom; Starter = $q.Starter; Setup = [string]$q.Setup; Answer = [string]$q.Answer; Tests = $tests; Image = [string]$q.Image; ImageName = [string]$q.ImageName }
    }
    $e = $script:Exam
    $o = [ordered]@{
        Format = "ExamRoomBuilder/2"; Title = $e.Title; SubjectCode = $e.SubjectCode
        Institution = $e.Institution; FacultyPasswordHash = $e.PasswordHash; MaxExits = $e.MaxExits; UseStartCode = [bool]$e.UseStartCode
        Paper = [ordered]@{
            University = $e.University; Institute = $e.Institute; ExamName = $e.ExamName; SubjectName = $e.SubjectName
            Date = $e.Date; Semester = $e.Semester; Time = $e.Time; SetName = $e.SetName
            Instructions = @(([string]$e.Instructions -split "`r?`n") | Where-Object { $_.Trim() })
            BloomWeightage = @($e.BloomWeightage); COCount = $e.COCount
        }
        SubmissionKey = [ordered]@{ Public = $e.KeyPublic; PrivateProtected = $e.KeyPrivate }
        Questions = $qs; LastGenerated = $e.LastGenerated
    }
    return ($o | ConvertTo-Json -Depth 8)
}
function Import-Project([string]$path) {
    $o = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json
    if (-not $o -or -not ($o.PSObject.Properties.Name -contains "Questions")) { throw "This file is not an exam made with $AppName." }
    $e = New-ExamModel
    $e.Title = [string]$o.Title; $e.SubjectCode = [string]$o.SubjectCode; $e.Institution = [string]$o.Institution
    $e.PasswordHash = [string]$o.FacultyPasswordHash
    $mx = 3; try { $mx = [int]$o.MaxExits } catch { }; if ($mx -lt 1 -or $mx -gt 5) { $mx = 3 }; $e.MaxExits = $mx
    try { $e.UseStartCode = [bool]$o.UseStartCode } catch { }
    $e.LastGenerated = $o.LastGenerated
    if ($o.SubmissionKey) { $e.KeyPublic = [string]$o.SubmissionKey.Public; $e.KeyPrivate = [string]$o.SubmissionKey.PrivateProtected }
    if ($o.Paper) {
        $p = $o.Paper
        foreach ($k in "University", "Institute", "ExamName", "SubjectName", "Date", "Semester", "Time", "SetName") { if ($null -ne $p.$k) { $e[$k] = [string]$p.$k } }
        if ($p.Instructions) { $e.Instructions = (@($p.Instructions) -join "`r`n") }
        if ($p.BloomWeightage -and @($p.BloomWeightage).Count -eq 6) { $e.BloomWeightage = @($p.BloomWeightage | ForEach-Object { [int]$_ }) }
        if ($p.COCount) { $e.COCount = [Math]::Min(10, [Math]::Max(1, [int]$p.COCount)) }
    }
    foreach ($jq in @($o.Questions)) {
        if ($null -eq $jq) { continue }
        $tl = New-TestList
        foreach ($jt in @($jq.Tests)) { if ($null -ne $jt) { $tc = New-Object ExamRoom.TestCase; $tc.Input = [string]$jt.Input; $tc.Expected = [string]$jt.Expected; $tl.Add($tc) } }
        $type = ([string]$jq.Type).ToLower(); if ($TypeCodes -notcontains $type) { $type = "text" }
        # older exam files have no NewMain: every question was its own main question
        $nm = $true; if ($jq.PSObject.Properties.Name -contains "NewMain") { $nm = [bool]$jq.NewMain }
        $bi = Get-BloomIndex $jq.Bloom; $bloom = "Apply"; if ($bi -ge 0) { $bloom = $BloomLevels[$bi] }
        [void]$e.Questions.Add(@{ NewMain = $nm; Title = [string]$jq.Title; Text = [string]$jq.Text; Type = $type; Marks = [string]$jq.Marks
                                  CO = [string]$jq.CO; Bloom = $bloom; Starter = [string]$jq.Starter; Setup = [string]$jq.Setup; Answer = [string]$jq.Answer; Tests = $tl
                                  Image = [string]$jq.Image; ImageName = [string]$jq.ImageName })
    }
    return $e
}
function Save-Project([bool]$askPath) {
    Save-CurrentQuestion; Read-ExamDetails
    if (-not (Apply-Password)) { return $false }
    $path = $script:ProjectPath
    if ($askPath -or -not $path) {
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Filter = "Exam files (*.exam.json)|*.exam.json|All files (*.*)|*.*"
        $base = (($script:Exam.SubjectCode + " " + $script:Exam.Title) -replace '[^A-Za-z0-9]+', '_').Trim('_'); if (-not $base) { $base = "New_exam" }
        $dlg.FileName = $base + ".exam.json"
        if ($script:ProjectPath) { $dlg.InitialDirectory = Split-Path $script:ProjectPath -Parent }
        if ($dlg.ShowDialog($window) -ne $true) { return $false }
        $path = $dlg.FileName
    }
    [System.IO.File]::WriteAllText($path, (ConvertTo-ProjectJson), $Utf8NoBom)
    $script:ProjectPath = $path; $script:Dirty = $false; Update-WindowTitle
    Set-Status ("Saved: " + $path)
    return $true
}
# Ask to save unsaved changes. Returns $false if the user cancelled.
function Confirm-Discard {
    Save-CurrentQuestion
    if (-not $script:Dirty) { return $true }
    $r = Show-Msg "This exam has unsaved changes. Save them first?" "Question" "YesNoCancel"
    if ($r -eq "Cancel") { return $false }
    if ($r -eq "Yes") { return (Save-Project $false) }
    return $true
}

# ---- checks before generating ----
function Get-QuestionProblems([bool]$forPaper) {
    $errs = @()
    if ($script:Exam.Questions.Count -eq 0) { $errs += "The exam has no questions." }
    $labels = Get-QLabels
    $classes = @{}
    for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
        $q = $script:Exam.Questions[$i]; $tag = $labels[$i]
        if (-not ([string]$q.Text).Trim()) { $errs += "$tag has no question text." }
        $mk = 0
        if (-not [int]::TryParse([string]$q.Marks, [ref]$mk) -or $mk -lt 1 -or $mk -gt 1000) { $errs += "$tag : marks must be a whole number from 1 to 1000." }
        if ($forPaper) {
            $cm = [regex]::Match([string]$q.CO, '^\s*CO\s*(\d+)\s*$', 'IgnoreCase')
            if (-not $cm.Success -or [int]$cm.Groups[1].Value -lt 1 -or [int]$cm.Groups[1].Value -gt $script:Exam.COCount) { $errs += "$tag : CO must be one of CO1 to CO$($script:Exam.COCount)." }
            if ((Get-BloomIndex $q.Bloom) -lt 0) { $errs += "$tag : choose a Bloom level." }
        } elseif ($q.Type -eq "java") {
            $cls = Get-JavaClass $q.Starter
            if (-not $cls) { $errs += "$tag (Java): the starter code needs a 'public class Name' (use 'Insert default starter code')." }
            elseif ($classes.ContainsKey($cls)) { $errs += "$tag (Java): class name '$cls' is also used by $($classes[$cls]) - each Java question needs its own class name." }
            else { $classes[$cls] = $tag }
        } elseif ($q.Type -eq "sql" -and (([string]$q.Setup).Trim() -or ([string]$q.Answer).Trim())) {
            # the faculty's own tables script and correct answer must run without errors
            $exe = Find-Sqlite
            if ($exe) {
                $r = Invoke-Sql $exe ([string]$q.Setup) ([string]$q.Answer) "" $SqliteArgsTest
                $e1 = @(($r.Err -split "`r?`n") | Where-Object { $_ -match '(?i)error' } | Select-Object -First 1)
                if ($e1.Count) { $errs += "$tag (SQL): your tables script or correct answer gives an error - " + $e1[0].Trim() }
            }
        } elseif ($q.Type -eq "oracle" -and (([string]$q.Setup).Trim() -or ([string]$q.Answer).Trim())) {
            # the faculty's own tables script and correct answer must run without errors on Oracle XE
            $exe = Find-Sqlplus
            if ($exe) {
                $r = Invoke-Oracle $exe ([string]$q.Setup) ([string]$q.Answer) "" $false
                if ($r.Connected -and $r.Err.Trim()) {
                    $e1 = @(($r.Err -split "`r?`n") | Where-Object { $_ -match '^(ORA|PLS|SP2)-' } | Select-Object -First 1)
                    if ($e1.Count) { $errs += "$tag (Oracle): your tables script or correct answer gives an error - " + $e1[0].Trim() }
                }
            }
        }
    }
    return ,$errs
}
function Get-ExamProblems {
    $errs = @()
    if (-not $script:Exam.Title) { $errs += "The exam has no title (Exam room tab)." }
    if (-not $script:Exam.PasswordHash) { $errs += "No faculty password is set (it is needed to unlock locked exams and to evaluate)." }
    $errs += Get-QuestionProblems $false
    return ,$errs
}
function Get-PaperProblems {
    $errs = @()
    if (-not $script:Exam.University) { $errs += "University is empty (Question paper tab)." }
    if (-not $script:Exam.ExamName) { $errs += "Examination is empty (Question paper tab)." }
    if (-not $script:Exam.SubjectCode) { $errs += "Subject code is empty (Exam room tab)." }
    if (-not $script:Exam.SubjectName) { $errs += "Subject name is empty (Question paper tab)." }
    $errs += Get-QuestionProblems $true
    return ,$errs
}

# After a "please fix" message: open the tab with the first empty required field and put the cursor in it.
function Show-FirstMissing([bool]$forPaper) {
    $e = $script:Exam
    $target = $null; $tab = $null
    if ($forPaper) {
        if (-not $e.University) { $target = $txtUniversity; $tab = $tabPaper }
        elseif (-not $e.ExamName) { $target = $txtExamName; $tab = $tabPaper }
        elseif (-not $e.SubjectCode) { $target = $txtSubject; $tab = $tabRoom }
        elseif (-not $e.SubjectName) { $target = $txtSubjectName; $tab = $tabPaper }
    } else {
        if (-not $e.Title) { $target = $txtTitle; $tab = $tabRoom }
        elseif (-not $e.PasswordHash) { $target = $pwd1; $tab = $tabRoom }
    }
    if ($tab) {
        $tab.IsSelected = $true
        # focus after the tab has drawn its contents
        # (closures cannot see script variables, so the window is passed in as a local)
        $win = $window
        [void]$win.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ContextIdle, [Action]{
            $win.UpdateLayout(); [void]$target.Focus(); [void][System.Windows.Input.Keyboard]::Focus($target) }.GetNewClosure())
    }
}

function Write-TextFile([string]$path, [string[]]$lines) { [System.IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), $Utf8NoBom) }

# ======================================================================
#  QUESTION PAPER (.docx in the GMIU Set A layout, PDF via Word)
#  A4, margins L1440 R849 T142 B0 twips; header Century Schoolbook bold
#  16/12 pt; question text Times New Roman 12 pt justified; faculty table
#  658|563|5995|1003|710|629 with borders; student table 658|563|7167|1260.
# ======================================================================
$CSFont = "Century Schoolbook"
function X-Esc([string]$s) {
    if ($null -eq $s) { return "" }
    $s = ($s -replace "`t", " ") -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    return $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;")
}
function X-Run([string]$text, [string]$font, [int]$size, [bool]$bold) {
    $rpr = ""
    if ($font) { $rpr += '<w:rFonts w:ascii="' + $font + '" w:hAnsi="' + $font + '" w:cs="Times New Roman"/>' }
    if ($bold) { $rpr += '<w:b/><w:bCs/>' }
    $rpr += '<w:sz w:val="' + $size + '"/><w:szCs w:val="' + $size + '"/>'
    return '<w:r><w:rPr>' + $rpr + '</w:rPr><w:t xml:space="preserve">' + (X-Esc $text) + '</w:t></w:r>'
}
# $o keys: num, tab, before, after, line, indLeft, jc   (Word needs this element order)
function X-Para([string]$runs, [hashtable]$o = @{}) {
    $p = ""
    if ($o.num) { $p += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' }
    if ($o.tab) { $p += '<w:tabs><w:tab w:val="left" w:pos="' + $o.tab + '"/></w:tabs>' }
    if ($o.before -or $o.after -or $o.line) {
        $p += '<w:spacing'
        if ($o.before) { $p += ' w:before="' + $o.before + '"' }
        if ($o.after) { $p += ' w:after="' + $o.after + '"' }
        if ($o.line) { $p += ' w:line="' + $o.line + '" w:lineRule="auto"' }
        $p += '/>'
    }
    if ($o.indLeft) { $p += '<w:ind w:left="' + $o.indLeft + '"/>' }
    if ($o.jc) { $p += '<w:jc w:val="' + $o.jc + '"/>' }
    return '<w:p><w:pPr>' + $p + '</w:pPr>' + $runs + '</w:p>'
}
function X-Cell([int]$w, [bool]$vCenter, [string]$content) {
    $va = ""; if ($vCenter) { $va = '<w:vAlign w:val="center"/>' }
    if (-not $content) { $content = '<w:p/>' }
    return '<w:tc><w:tcPr><w:tcW w:w="' + $w + '" w:type="dxa"/>' + $va + '</w:tcPr>' + $content + '</w:tc>'
}
function X-Row([string[]]$cells) { return '<w:tr>' + ($cells -join '') + '</w:tr>' }
function X-Table([int[]]$widths, [int]$total, $indent, [bool]$borders, [string[]]$rows) {
    $t = '<w:tbl><w:tblPr><w:tblW w:w="' + $total + '" w:type="dxa"/>'
    if ($null -ne $indent) { $t += '<w:tblInd w:w="' + $indent + '" w:type="dxa"/>' }
    if ($borders) {
        $t += '<w:tblBorders>'
        foreach ($s in "top", "left", "bottom", "right", "insideH", "insideV") { $t += '<w:' + $s + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>' }
        $t += '</w:tblBorders>'
    }
    $t += '<w:tblLayout w:type="fixed"/><w:tblLook w:val="01E0" w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="0" w:noVBand="0"/></w:tblPr><w:tblGrid>'
    foreach ($w in $widths) { $t += '<w:gridCol w:w="' + $w + '"/>' }
    return $t + '</w:tblGrid>' + ($rows -join '') + '</w:tbl>'
}
function X-CPara([string]$text, [string]$font, [bool]$bold) { return X-Para (X-Run $text $font 24 $bold) @{ jc = "center" } }
function X-QText([string]$text, $afterLast) {
    $lines = @(([string]$text).TrimEnd() -split "`r?`n")
    $out = ""
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $o = @{ jc = "both" }; if ($i -eq $lines.Count - 1 -and $afterLast) { $o.after = $afterLast }
        $out += X-Para (X-Run $lines[$i] "" 24 $false) $o
    }
    return $out
}
# A question's picture as an inline Word drawing, centred under the question text and scaled to the
# cell width (max ~9 cm high). The picture bytes are collected in $script:PaperImages for Write-Docx.
$script:PaperImages = New-Object System.Collections.ArrayList
function X-ImagePara($q, [int]$cellTwips, $after) {
    if (-not $q.Image) { return "" }
    try {
        $b = [Convert]::FromBase64String([string]$q.Image); $kind = Get-ImageKind $b
        if (-not $kind) { return "" }
        $bmp = New-BitmapFromBytes $b
    } catch { return "" }
    $n = $script:PaperImages.Count + 1
    $rid = "rIdImg$n"; $name = "image$n.$kind"
    [void]$script:PaperImages.Add(@{ Rid = $rid; Path = "word/media/$name"; Target = "media/$name"; Bytes = $b })
    $cx = [double]$bmp.PixelWidth * 9525; $cy = [double]$bmp.PixelHeight * 9525          # EMU at 96 dpi
    $s = [Math]::Min(1.0, [Math]::Min((($cellTwips - 300) * 635.0) / $cx, (3.6 * 914400) / $cy))
    $cx = [long]($cx * $s); $cy = [long]($cy * $s)
    $o = @{ jc = "center"; before = 80; after = 80 }; if ($after) { $o.after = $after }
    $pic = '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + $cx + '" cy="' + $cy + '"/>' +
           '<wp:docPr id="' + $n + '" name="Picture ' + $n + '"/>' +
           '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
           '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="' + $n + '" name="' + $name + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
           '<pic:blipFill><a:blip r:embed="' + $rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
           '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + $cx + '" cy="' + $cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
           '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    return X-Para $pic $o
}
function Get-COMarks {
    $n = [Math]::Max(1, [int]$script:Exam.COCount); $v = @(0) * $n
    foreach ($q in $script:Exam.Questions) {
        $cm = [regex]::Match([string]$q.CO, '(\d+)')
        if ($cm.Success) { $k = [int]$cm.Groups[1].Value; if ($k -ge 1 -and $k -le $n) { $v[$k - 1] += [int]$q.Marks } }
    }
    return ,$v
}
function Get-BloomMarks {
    $v = @(0, 0, 0, 0, 0, 0)
    foreach ($q in $script:Exam.Questions) { $bi = Get-BloomIndex $q.Bloom; if ($bi -ge 0) { $v[$bi] += [int]$q.Marks } }
    return ,$v
}

function Build-PaperXml([bool]$faculty) {
    $e = $script:Exam
    $script:PaperImages = New-Object System.Collections.ArrayList
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((X-Para "" @{ after = 120; jc = "center" }))
    [void]$sb.Append((X-Para (X-Run $e.University $CSFont 32 $true) @{ after = 120; jc = "center" }))
    foreach ($line in @($e.Institute, $e.ExamName)) { if ($line) { [void]$sb.Append((X-Para (X-Run $line $CSFont 24 $true) @{ line = 276; jc = "center" })) } }
    [void]$sb.Append((X-Para "" @{ line = 276; jc = "center" }))

    $total = 0; foreach ($q in $e.Questions) { $total += [int]$q.Marks }
    $info = @(
        @("Enrollment No.:___________________", ""),
        @(("Subject Code: " + $e.SubjectCode), ("Date: " + $e.Date)),
        @(("Subject Name: " + $e.SubjectName), ("Semester: " + $e.Semester)),
        @(("Time:" + $e.Time), ("Total Marks: " + $total)))
    $rows = @()
    foreach ($pair in $info) {
        $l = X-Para (X-Run $pair[0] $CSFont 24 $true) @{ line = 276 }
        $r = if ($pair[1]) { X-Para (X-Run $pair[1] $CSFont 24 $true) @{ line = 276 } } else { X-Para "" @{ line = 276 } }
        $rows += X-Row @((X-Cell 6588 $false $l), (X-Cell 3245 $false $r))
    }
    [void]$sb.Append((X-Table @(6588, 3245) 9833 $null $false $rows))

    $ins = @(([string]$e.Instructions -split "`r?`n") | Where-Object { $_.Trim() })
    if ($ins.Count) {
        [void]$sb.Append((X-Para (X-Run " Instructions:" $CSFont 24 $true) @{ line = 276; jc = "both" }))
        foreach ($i in $ins) { [void]$sb.Append((X-Para (X-Run $i.Trim() $CSFont 24 $true) @{ num = $true; tab = 1080; line = 276 })) }
    }
    [void]$sb.Append((X-Para "" @{ tab = 1080; indLeft = 1080 }))

    $groups = Get-MainGroups
    $rows = @()
    # column widths = the table grid of the GMIU Set A paper (CO column is 710 so "CO1" fits on one line)
    if ($faculty) { $w = @(658, 563, 5995, 1003, 710, 629) } else { $w = @(658, 563, 7167, 1260) }
    # "Q.10" and up do not fit the label column (it wraps to "Q.1" / "0"): widen it, the question text gives the room
    if (@($script:Exam.Questions | Where-Object { $_.NewMain }).Count -ge 10) { $w[0] += 200; $w[2] -= 200 }
    if ($faculty) {
        $rows += X-Row @((X-Cell $w[0] $false ""), (X-Cell $w[1] $false ""), (X-Cell $w[2] $false ""),
                         (X-Cell $w[3] $false (X-CPara "Marks" $CSFont $true)), (X-Cell $w[4] $true (X-CPara "CO" $CSFont $true)),
                         (X-Cell $w[5] $false (X-CPara "BL" $CSFont $true)))
    } else {
        $rows += X-Row @((X-Cell $w[0] $false ""), (X-Cell $w[1] $false ""), (X-Cell $w[2] $false ""), (X-Cell $w[3] $false (X-CPara "Marks" $CSFont $true)))
    }
    for ($gi = 0; $gi -lt $groups.Count; $gi++) {
        $parts = $groups[$gi]
        for ($pi = 0; $pi -lt $parts.Count; $pi++) {
            $q = $parts[$pi]
            $ql = ""; if ($pi -eq 0) { $ql = "Q." + ($gi + 1) }
            $pl = ""; if ($parts.Count -gt 1) { $pl = "(" + [char](97 + $pi) + ")" }
            $mk = "{0:00}" -f [int]$q.Marks
            if ($faculty) {
                $bi = Get-BloomIndex $q.Bloom; $bl = ""; if ($bi -ge 0) { $bl = $BloomCodes[$bi] }
                $rows += X-Row @((X-Cell $w[0] $false (X-CPara $ql $CSFont $true)), (X-Cell $w[1] $false (X-CPara $pl $CSFont $true)),
                                 (X-Cell $w[2] $false ((X-QText $q.Text $null) + (X-ImagePara $q $w[2] $null))), (X-Cell $w[3] $true (X-CPara $mk $CSFont $true)),
                                 (X-Cell $w[4] $true (X-CPara ([string]$q.CO).Trim().ToUpper() "" $false)), (X-Cell $w[5] $true (X-CPara $bl "" $false)))
            } else {
                $rows += X-Row @((X-Cell $w[0] $false (X-CPara $ql $CSFont $true)), (X-Cell $w[1] $false (X-CPara $pl $CSFont $true)),
                                 (X-Cell $w[2] $false ((X-QText $q.Text 240) + (X-ImagePara $q $w[2] 240))), (X-Cell $w[3] $true (X-CPara $mk $CSFont $true)))
            }
        }
    }
    if ($faculty) { [void]$sb.Append((X-Table $w 9558 $null $true $rows)) } else { [void]$sb.Append((X-Table $w 9648 $null $false $rows)) }

    if ($faculty) {
        [void]$sb.Append((X-Para "")); [void]$sb.Append((X-Para ""))
        [void]$sb.Append((X-Para (X-Run "CO and Marks Distribution (this paper):" "" 24 $true)))
        $n = [Math]::Max(1, [int]$e.COCount); $colw = [int][Math]::Floor((1404 * 6) / $n)
        $co = Get-COMarks
        $r1 = @(X-Cell 1841 $false (X-CPara "CO" "" $true)); $r2 = @(X-Cell 1841 $false (X-CPara "Marks" "" $true)); $widths = @(1841)
        for ($i = 0; $i -lt $n; $i++) {
            $widths += $colw
            $r1 += X-Cell $colw $false (X-CPara ("CO" + ($i + 1)) "" $true)
            $val = "--"; if ($co[$i] -gt 0) { $val = [string]$co[$i] }
            $r2 += X-Cell $colw $false (X-CPara $val "" $false)
        }
        [void]$sb.Append((X-Table $widths (($widths | Measure-Object -Sum).Sum) (-432) $true @((X-Row $r1), (X-Row $r2))))

        [void]$sb.Append((X-Para ""))
        [void]$sb.Append((X-Para (X-Run "Bloom's Taxonomy and Marks Distribution (this paper):" "" 24 $true)))
        $bw = @(2520, 820, 1403, 1403, 1403, 1403, 1403)
        $bm = Get-BloomMarks
        $h = @(X-Cell $bw[0] $false (X-CPara "Bloom's Taxonomy" "" $true))
        $wt = @(X-Cell $bw[0] $false (X-CPara "% Weightage As per Syllabus" "" $true))
        $mkRow = @(X-Cell $bw[0] $false (X-CPara "Marks (This Paper)" "" $true))
        for ($i = 0; $i -lt 6; $i++) {
            $h += X-Cell $bw[$i + 1] $true (X-CPara $BloomCodes[$i] "" $true)
            $wt += X-Cell $bw[$i + 1] $true (X-CPara ([string]$e.BloomWeightage[$i] + "%") "" $false)
            $mkRow += X-Cell $bw[$i + 1] $true (X-CPara ([string]$bm[$i]) "" $false)
        }
        [void]$sb.Append((X-Table $bw (($bw | Measure-Object -Sum).Sum) (-522) $true @((X-Row $h), (X-Row $wt), (X-Row $mkRow))))
    }
    [void]$sb.Append((X-Para ""))

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>' +
        $sb.ToString() +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="142" w:right="849" w:bottom="0" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>'
}

$DocxParts = [ordered]@{
    "[Content_Types].xml" = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'
    "_rels/.rels" = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    "word/_rels/document.xml.rels" = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'
    "word/styles.xml" = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>'
    "word/numbering.xml" = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1080" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Century Schoolbook" w:hAnsi="Century Schoolbook"/><w:b/><w:sz w:val="24"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
}
function Write-Docx([string]$path, [bool]$faculty) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    $zip = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $parts = [ordered]@{}; foreach ($k in $DocxParts.Keys) { $parts[$k] = $DocxParts[$k] }
        $parts["word/document.xml"] = Build-PaperXml $faculty
        # question pictures: one relationship + one media file each, and the picture content types
        $rels = ""
        foreach ($im in $script:PaperImages) { $rels += '<Relationship Id="' + $im.Rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="' + $im.Target + '"/>' }
        $parts["word/_rels/document.xml.rels"] = $parts["word/_rels/document.xml.rels"].Replace('</Relationships>', $rels + '</Relationships>')
        $parts["[Content_Types].xml"] = $parts["[Content_Types].xml"].Replace('<Default Extension="xml" ContentType="application/xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>')
        foreach ($k in $parts.Keys) {
            $entry = $zip.CreateEntry($k, [System.IO.Compression.CompressionLevel]::Optimal)
            $sw = New-Object System.IO.StreamWriter($entry.Open(), $Utf8NoBom)
            try { $sw.Write($parts[$k]) } finally { $sw.Dispose() }
        }
        foreach ($im in $script:PaperImages) {
            $entry = $zip.CreateEntry($im.Path, [System.IO.Compression.CompressionLevel]::NoCompression)
            $st = $entry.Open(); try { $st.Write($im.Bytes, 0, $im.Bytes.Length) } finally { $st.Dispose() }
        }
    } finally { $zip.Dispose() }
}
function Get-PaperFileStem([bool]$faculty) {
    $who = "Students"; if ($faculty) { $who = "Faculty" }
    $subj = (($script:Exam.SubjectCode + " " + $script:Exam.SubjectName).Trim())
    $stem = "$subj Question Paper $who"
    if ($script:Exam.SetName) { $stem += " Set " + $script:Exam.SetName }
    return ($stem -replace '[\\/:*?"<>|]', '-').Trim()
}
# Writes both .docx files (and PDFs through Word if $pdf). Returns a summary hashtable.
function Write-QuestionPapers([string]$dir, [bool]$pdf) {
    $res = @{ Files = @(); PdfError = "" }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $fd = Join-Path $dir ((Get-PaperFileStem $true) + ".docx")
    $sd = Join-Path $dir ((Get-PaperFileStem $false) + ".docx")
    Write-Docx $fd $true; Write-Docx $sd $false
    $res.Files += $fd; $res.Files += $sd
    if ($pdf) {
        $word = $null
        try {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false; $word.DisplayAlerts = 0
            foreach ($d in @($fd, $sd)) {
                $p = [System.IO.Path]::ChangeExtension($d, ".pdf")
                $doc = $word.Documents.Open($d, $false, $true)
                try { $doc.ExportAsFixedFormat($p, 17) } finally { $doc.Close($false) }
                $res.Files += $p
            }
        } catch {
            $res.PdfError = "The PDF could not be made with Microsoft Word (" + $_.Exception.Message + "). The .docx files are ready - open them in Word and use Save As PDF."
        } finally {
            if ($word) { try { $word.Quit() } catch { }; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
        }
    }
    return $res
}

function Generate-Paper {
    Save-CurrentQuestion; Read-ExamDetails
    $errs = Get-PaperProblems
    if ($errs.Count -gt 0) {
        [void](Show-Msg ("Please fix these before generating the question paper:`r`n`r`n- " + ($errs -join "`r`n- ")) "Warning")
        Show-FirstMissing $true
        return
    }
    $start = $null
    if ($script:LastOutDir -and (Test-Path -LiteralPath $script:LastOutDir)) { $start = $script:LastOutDir }
    elseif ($script:ProjectPath) { $start = Split-Path $script:ProjectPath -Parent }
    $out = Select-Folder "Choose the folder where the question papers should be saved" $start $window
    if (-not $out) { return }
    $script:LastOutDir = $out
    $existing = @()
    foreach ($f in @($true, $false)) { foreach ($ext in ".docx", ".pdf") { $p = Join-Path $out ((Get-PaperFileStem $f) + $ext); if (Test-Path -LiteralPath $p) { $existing += $p } } }
    if ($existing.Count -gt 0) {
        $r = Show-Msg ("These files already exist and will be REPLACED:`r`n`r`n" + ($existing -join "`r`n") + "`r`n`r`nContinue?") "Warning" "YesNo"
        if ($r -ne "Yes") { return }
    }
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    Set-Status "Making the question papers (Word is converting them to PDF)..."
    try { $res = Write-QuestionPapers $out $true }
    finally { $window.Cursor = $null }
    $msg = "The question papers are ready:`r`n`r`n" + (($res.Files | ForEach-Object { "  " + (Split-Path $_ -Leaf) }) -join "`r`n")
    if ($res.PdfError) { $msg += "`r`n`r`nNOTE: " + $res.PdfError }
    $msg += "`r`n`r`nFolder: " + $out + "`r`n`r`nOpen the folder now?"
    Set-Status ("Question papers saved in " + $out)
    if ((Show-Msg $msg "Information" "YesNo") -eq "Yes") { Start-Process explorer.exe -ArgumentList ('"' + $out + '"') }
}

# ======================================================================
#  EXAM ROOM
# ======================================================================
function Generate-Room {
    Save-CurrentQuestion; Read-ExamDetails
    if (-not (Apply-Password)) { return }
    $errs = Get-ExamProblems
    if ($errs.Count -gt 0) {
        [void](Show-Msg ("Please fix these before generating the exam room:`r`n`r`n- " + ($errs -join "`r`n- ")) "Warning")
        Show-FirstMissing $false
        return
    }
    if (-not (Ensure-ExamKeys)) { return }       # the room seals submissions with this exam's key
    $start = $null
    if ($script:LastOutDir -and (Test-Path -LiteralPath $script:LastOutDir)) { $start = $script:LastOutDir }
    elseif ($script:ProjectPath) { $start = Split-Path $script:ProjectPath -Parent }
    $out = Select-Folder "Choose the folder where the exam room should be created" $start $window
    if (-not $out) { return }
    $script:LastOutDir = $out

    $safe = (($script:Exam.SubjectCode + " " + $script:Exam.Title) -replace '[^A-Za-z0-9]+', '_').Trim('_')
    if ($safe.Length -gt 50) { $safe = $safe.Substring(0, 50).Trim('_') }
    if (-not $safe) { $safe = "Exam" }
    $studentDir = Join-Path $out ($safe + "_StudentRoom")
    $studentZip = $studentDir + ".zip"
    $facultyDir = Join-Path $out ($safe + "_FacultyTools")
    $existing = @($studentDir, $studentZip, $facultyDir | Where-Object { Test-Path -LiteralPath $_ })
    if ($existing.Count -gt 0) {
        $r = Show-Msg ("These already exist and will be REPLACED:`r`n`r`n" + ($existing -join "`r`n") + "`r`n`r`nAny student work or submissions inside them will be lost. Continue?") "Warning" "YesNo"
        if ($r -ne "Yes") { return }
        foreach ($x in $existing) { Remove-Item -LiteralPath $x -Recurse -Force }
    }
    # OPTIONAL: lock the ENTIRE room behind one exam code (encrypts exam.json + ExamRoom.ps1 into
    # room.sealed). The code comes from the "Exam code" field on the Exam room tab; a room lock supersedes
    # the per-question Start code, so students only ever face ONE code (two codes would be confusing).
    $script:LastSealCode = ""
    $sealCode = [string]$txtRoomCode.Text
    $sealing = ($sealCode -and $sealCode.Trim())
    if ($sealing) { $sealCode = $sealCode.Trim() }

    # when locking the whole room, skip the separate Start code so students never face two codes
    $savedUseStart = $script:Exam.UseStartCode
    if ($sealing) { $script:Exam.UseStartCode = $false }
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    try { [void](Build-ExamRoomFiles $studentDir $studentZip $facultyDir $safe) }
    finally { $window.Cursor = $null; $script:Exam.UseStartCode = $savedUseStart }
    $script:Dirty = $true; Update-WindowTitle

    if ($sealing) {
        $window.Cursor = [System.Windows.Input.Cursors]::Wait
        try { Seal-RoomFolder $studentDir $studentZip $sealCode; $script:LastSealCode = $sealCode; Set-Status "Exam room locked with a code." }
        catch { [void](Show-Msg ("The room was generated but could NOT be locked with a code:`r`n" + $_.Exception.Message) "Warning") }
        finally { $window.Cursor = $null }
    }
    # the exam now holds the key that opens this room's sealed submissions: save it right away, so the key
    # is never lost by closing the app without saving (Evaluate needs it)
    $savedMsg = ""
    if ($script:ProjectPath) { if (Save-Project $false) { $savedMsg = "`r`n`r`nYour exam file was saved (it holds the key that opens the students' submissions):`r`n  " + $script:ProjectPath } }
    else {
        [void](Show-Msg "Now save your exam file. It holds the key that opens this room's sealed submissions - without it (or the _FacultyTools folder) they cannot be evaluated." "Information")
        if (Save-Project $true) { $savedMsg = "`r`n`r`nYour exam file was saved:`r`n  " + $script:ProjectPath }
        else { $savedMsg = "`r`n`r`nYour exam file is NOT saved - use the exam file in the _FacultyTools folder to evaluate." }
    }

    Set-Status ("Exam room generated in " + $out)
    $codeMsg = ""
    if ($script:Exam.LastGenerated -and $script:Exam.LastGenerated.StartCode) {
        $codeMsg = "`r`n`r`nEXAM START CODE:   " + $script:Exam.LastGenerated.StartCode + "`r`nAnnounce it when the exam starts (students cannot read the questions without it). It is also in " + (Join-Path $facultyDir "START_CODE.txt") + " and in your exam file."
    }
    $sealMsg = ""
    if ($script:LastSealCode) { $sealMsg = "`r`n`r`nROOM LOCK CODE:   " + $script:LastSealCode + "`r`nThe whole room is encrypted into room.sealed. Students type this code to open it (announce it at exam start). Without it, exam.json and ExamRoom.ps1 cannot be read or edited." }
    $r = Show-Msg ("The exam room is ready.`r`n`r`nFOR STUDENTS (copy to the lab PCs):`r`n  " + $studentDir + "`r`n  " + $studentZip +
                   "`r`n`r`nFOR YOU ONLY (evaluate submissions):`r`n  " + $facultyDir + $savedMsg + $codeMsg + $sealMsg +
                   "`r`n`r`nOpen the folder now?") "Information" "YesNo"
    if ($r -eq "Yes") { Start-Process explorer.exe -ArgumentList ('"' + $out + '"') }
}

# Writes the student room folder + zip and the faculty tools folder (no dialogs).
function Build-ExamRoomFiles([string]$studentDir, [string]$studentZip, [string]$facultyDir, [string]$safe) {
        # ---- the exam file the students get (NO test cases, only the password fingerprint) ----
        $labels = Get-QLabels
        $qs = @()
        for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
            $q = $script:Exam.Questions[$i]
            $qs += [ordered]@{ Label = $labels[$i]; Title = (Get-QShortTitle $q 60); Text = $q.Text; Type = $q.Type; Marks = [int]$q.Marks; CO = $q.CO; Bloom = $q.Bloom; Starter = $q.Starter; Setup = [string]$q.Setup; Image = [string]$q.Image; ImageName = [string]$q.ImageName }
        }
        $studentExam = [ordered]@{
            Format = "ExamRoom-Student/2"; Title = $script:Exam.Title; SubjectCode = $script:Exam.SubjectCode
            Institution = $script:Exam.Institution; FacultyPasswordHash = (New-PasswordVerifier $script:Exam.PasswordHash)
            MaxExits = $script:Exam.MaxExits; SubmissionKey = $script:Exam.KeyPublic; Questions = $qs
        }
        $startCode = ""
        if ($script:Exam.UseStartCode) {
            $startCode = New-StartCode
            $studentExam.Remove("Questions")
            $studentExam.Languages = @($script:Exam.Questions | ForEach-Object { [string]$_.Type } | Where-Object { $_ -and $_ -ne "text" } | Select-Object -Unique)
            $studentExam.Locked = (Protect-Questions (ConvertTo-Json -InputObject @($qs) -Depth 6 -Compress) $startCode)
        }
        $examJson = $studentExam | ConvertTo-Json -Depth 6
        $total = 0; foreach ($q in $script:Exam.Questions) { $total += [int]$q.Marks }

        # ---- student room ----
        New-Item -ItemType Directory -Path $studentDir | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $studentDir "exam.json"), $examJson, $Utf8NoBom)
        # SEAL: the room refuses to start if exam.json is changed (its fingerprint is written into the room program)
        $examSha = (Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $studentDir "exam.json")).Hash.ToLower()
        $roomText = [System.IO.File]::ReadAllText($TemplatePath)
        $sealLine = '$ExamSeal  = ""        # SEAL:'
        if (([regex]::Matches($roomText, [regex]::Escape($sealLine))).Count -ne 1) { throw "The room template has no seal line - reinstall Exam Room Builder." }
        $roomText = $roomText.Replace($sealLine, '$ExamSeal  = "' + $examSha + '"        # SEAL:')
        [System.IO.File]::WriteAllText((Join-Path $studentDir "ExamRoom.ps1"), $roomText, $Utf8NoBom)
        Write-TextFile (Join-Path $studentDir "Start_Exam.bat") @(
            '@echo off',
            'rem Opens the exam room in a MAXIMIZED window - the classic console window (Windows 10 and 11):',
            'rem no tabs or split panes, a terminal tab would be a way out of the exam.',
            'rem PowerShell by its full path: on some PCs an installer has broken the PATH setting.',
            'set "EXAMPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"',
            'if not exist "%EXAMPS%" set "EXAMPS=powershell"',
            'if not exist "%~dp0ExamRoom.ps1" goto missing',
            'if not exist "%SystemRoot%\System32\conhost.exe" goto plain',
            'start "Exam" /max "%SystemRoot%\System32\conhost.exe" "%EXAMPS%" -ExecutionPolicy Bypass -NoProfile -STA -File "%~dp0ExamRoom.ps1"',
            'goto :eof',
            ':plain',
            'start "Exam" /max "%EXAMPS%" -ExecutionPolicy Bypass -NoProfile -STA -File "%~dp0ExamRoom.ps1"',
            'goto :eof',
            ':missing',
            'echo.',
            'echo   ExamRoom.ps1 was not found next to this file.',
            'echo   Right-click the exam zip, choose "Extract All", open the extracted folder',
            'echo   and start Start_Exam.bat from there.',
            'echo.',
            'pause')
        $ins = @(("=" * 75), ("  " + $script:Exam.Title))
        if ($script:Exam.SubjectCode) { $ins += ("  Subject code " + $script:Exam.SubjectCode) }
        $ins += @(("=" * 75), "",
            ("  This exam has " + $script:Exam.Questions.Count + " question part(s), " + $total + " marks in total."), "",
            "HOW TO START",
            "  Double-click  Start_Exam.bat . Enter your enrollment number and name.", "",
            "IF THE ROOM WON'T START (it closes at once, or says powershell / path not found)",
            "  This is almost always a broken Windows PATH on the PC. Double-click",
            "  Repair_PATH.bat in this folder and click 'Yes' when it asks for administrator",
            "  rights. It makes a backup first and only puts back the Windows folders in PATH -",
            "  nothing else is changed. RESTART the laptop, then start the exam again.", "",
            "EXAM RULES",
            "  The exam window is maximized and kept on top. If you LEAVE it (Alt+Tab,",
            "  another app or tab), your exam is LOCKED immediately: the window shows",
            "  EXAM VIOLATION, it is reported to your faculty, and only the faculty can",
            "  unlock it. Your answers so far are kept. Deleting files or starting a new",
            "  copy of the exam room does not remove a lock - this PC remembers it.",
            "  Anything copied before the exam cannot be pasted in (the clipboard is emptied).",
            "  Your programs may only read their input, calculate and print: programs that",
            "  start other programs, use the network, read files outside the exam folder or",
            "  use eval/exec are NOT run, and the attempt is reported to your faculty.", "",
            "THE MENU",
            "  Type a question NUMBER to read it and write your answer.",
            "  F5 (inside the editor) compiles and runs your code next to it: errors are marked on",
            "     their lines (Ctrl+E jumps to the next one), output and input appear on the right.",
            "  R  run one of your answers (optional; needs the compiler installed). It runs right",
            "     here like a normal terminal: type the input when it asks. Ctrl+C stops your program.",
            "  V  view all your answers      S  FINAL submit",
            "  I  view the picture of a question (when it has one; F2 inside the editor).",
            "     The picture opens inside the exam - this does NOT count as leaving it.",
            "  Q  quit - this LOCKS your exam (only the faculty can reopen it).",
            "  Closing the exam window before the final submit also LOCKS the exam.", "",
            "WRITING AN ANSWER (full-screen editor inside the exam window)",
            "  Arrow keys, Home/End, PgUp/PgDn   move the cursor",
            "  type normally, Enter              new line (auto-indents)",
            "  Tab indent     Ctrl+Z undo     Ctrl+K delete line     Ctrl+S save",
            "  F1  show the question again       Esc  back to the menu",
            "  Your answer is saved automatically whenever you pause typing.", "",
            "SUBMITTING (FINAL)",
            "  Choose S and type SUBMIT. This is your FINAL submission: your answers are",
            "  sealed (encrypted) into  <enrollment>_<subject>.examsub  and this exam room",
            "  then REMOVES itself from the PC. You cannot change anything afterwards.",
            "  Hand the .examsub file to your faculty. It cannot be opened or changed.")
        if ($startCode) { $ins += @("", "START CODE", "  The questions are locked until the exam starts. When you open the exam room it asks", "  for the EXAM START CODE - your faculty announces it in the exam hall.") }
        Write-TextFile (Join-Path $studentDir "STUDENT_INSTRUCTIONS.txt") $ins
        # ship the PATH-repair fix in EVERY student room so a student whose laptop has a broken system
        # PATH (room closes instantly / "powershell not found") can fix it without faculty help. These
        # survive sealing (Seal-RoomFolder removes only exam.json + ExamRoom.ps1), so sealed rooms get it too.
        if ($RepairBatPath -and (Test-Path -LiteralPath $RepairBatPath)) { Copy-Item -LiteralPath $RepairBatPath -Destination (Join-Path $studentDir "Repair_PATH.bat") -Force }
        if ($RepairPs1Path -and (Test-Path -LiteralPath $RepairPs1Path)) { Copy-Item -LiteralPath $RepairPs1Path -Destination (Join-Path $studentDir "Repair_PATH.ps1") -Force }
        Compress-Archive -Path (Join-Path $studentDir "*") -DestinationPath $studentZip -Force

        # ---- faculty folder: the full exam (test cases + the key that opens sealed submissions) ----
        # NOTE: the exam.json here is written later (after LastGenerated is set) so the _FacultyTools copy
        # carries the tamper-detection baseline too; see below.
        New-Item -ItemType Directory -Path $facultyDir | Out-Null
        Write-TextFile (Join-Path $facultyDir "FACULTY_README.txt") @(
            ("FACULTY - " + $script:Exam.Title), "",
            "Do NOT give this folder to students.", "",
            ("  " + $safe + ".exam.json  is the full exam: questions, hidden test cases and the"),
            "  password-protected key that opens the students' sealed submissions.", "",
            "TO EVALUATE",
            "  1. Collect the students' <enrollment>_<subject>.examsub files (one per student)",
            "     into one folder.",
            "  2. Open this exam in Exam Room Builder and click 'Evaluate submissions'.",
            "  3. Choose that folder and type the faculty password. Run the tests, mark,",
            "     'Save marks' - this also updates ONE class marks sheet (CSV for Excel,",
            "     one row per student) in that folder.",
            "  Marks are kept only on the faculty side (never sent back to students).")

        $sha = (Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $studentDir "exam.json")).Hash.ToLower()
        $roomSha = (Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $studentDir "ExamRoom.ps1")).Hash.ToLower()
        $script:Exam.LastGenerated = [ordered]@{ At = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss"); Folder = (Split-Path $studentDir -Parent); ExamSha256 = $sha; RoomSha256 = $roomSha; StartCode = $startCode }
        # write the faculty exam file NOW (after LastGenerated is set) so the _FacultyTools copy carries the
        # tamper-detection baseline (ExamSha256 / RoomSha256), not just the separately-saved project file.
        [System.IO.File]::WriteAllText((Join-Path $facultyDir ($safe + ".exam.json")), (ConvertTo-ProjectJson), $Utf8NoBom)
        if ($startCode) {
            Write-TextFile (Join-Path $facultyDir "START_CODE.txt") @(("EXAM START CODE - " + $script:Exam.Title), "", ("    " + $startCode), "",
                "The questions in this exam room are encrypted with this code.",
                "Announce it (e.g. write it on the board) when the exam STARTS - not before.",
                "Students type it when they open the exam room. Generating the room again makes a NEW code.")
        }
        return $sha
}

# ======================================================================
#  EVALUATE SUBMISSIONS  - load the students' zips, run the hidden test
#  cases, suggest marks, let the faculty mark, save + export a marks sheet
# ======================================================================
function Find-Tool([string[]]$names) {
    foreach ($nm in $names) {
        # skip the Microsoft Store "python" placeholder in WindowsApps
        $c = Get-Command $nm -CommandType Application -ErrorAction SilentlyContinue | Where-Object { $_.Source -notlike "*\WindowsApps\*" } | Select-Object -First 1
        if ($c) { return $c.Source }
    }
    return $null
}
# Run a program with input text, capture output, stop it after $timeoutSec seconds.
function Invoke-Program([string]$exe, [string]$arguments, [string]$dir, [string]$inputText, [int]$timeoutSec) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $exe; $psi.Arguments = $arguments; $psi.WorkingDirectory = $dir
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    # start the program while the console input encoding has no BOM, so no invisible BOM reaches it
    $oldIn = $null
    try { $oldIn = [Console]::InputEncoding; [Console]::InputEncoding = $Utf8NoBom } catch { }
    try { $p = [System.Diagnostics.Process]::Start($psi) }
    catch { return @{ Out = ""; Err = $_.Exception.Message; ExitCode = -1; TimedOut = $false; StartFailed = $true } }
    finally { if ($oldIn) { try { [Console]::InputEncoding = $oldIn } catch { } } }
    $outTask = $p.StandardOutput.ReadToEndAsync(); $errTask = $p.StandardError.ReadToEndAsync()
    # Feed stdin WITHOUT blocking the timeout. A synchronous Write() blocks once the OS pipe buffer fills if
    # the program never reads its input, so WaitForExit (and the timeout) would never be reached and grading
    # would hang. Write asynchronously and wait at most the run budget; if the write can't drain, the program
    # is stuck - kill it and report a timeout.
    $stdinStuck = $false
    try {
        $bs = $p.StandardInput.BaseStream
        if ($inputText) {
            $bytes = $Utf8NoBom.GetBytes($inputText)
            $wTask = $bs.WriteAsync($bytes, 0, $bytes.Length)
            if (-not $wTask.Wait($timeoutSec * 1000)) { try { $p.Kill() } catch { }; $stdinStuck = $true }
            else { $bs.Flush() }
        }
        if (-not $stdinStuck) { $bs.Close() }
    } catch { }
    if ($stdinStuck) {
        [void]$p.WaitForExit(3000)
        return @{ Out = $outTask.Result; Err = $errTask.Result; ExitCode = -1; TimedOut = $true; StartFailed = $false }
    }
    $finished = $p.WaitForExit($timeoutSec * 1000)
    if (-not $finished) { try { $p.Kill() } catch { }; [void]$p.WaitForExit(3000) }
    $code = -1; if ($finished) { $code = $p.ExitCode }
    return @{ Out = $outTask.Result; Err = $errTask.Result; ExitCode = $code; TimedOut = (-not $finished); StartFailed = $false }
}
# Compare outputs ignoring trailing spaces on each line, Windows/Unix line endings and blank lines at the end.
function Get-NormalizedOutput([string]$s) {
    $lines = @(([string]$s -replace "`r", "") -split "`n" | ForEach-Object { $_.TrimEnd() })
    return (($lines -join "`n").Trim("`n"))
}

# Run SQL in SQLite (safe mode, fresh in-memory database): the Oracle layer, the tables, the answer, a check query.
function Invoke-Sql([string]$exe, [string]$setup, [string]$answer, [string]$check, [string]$sqliteArgs) {
    $r = Invoke-Program $exe $sqliteArgs $env:TEMP (Get-SqlScript $setup $answer $check) 20
    $r.Err = Convert-SqlMessage $r.Err (Get-SqlAnswerOffset $setup)
    return $r
}
# SQL question: compare the student's output with the faculty's correct answer (or the typed expected output).
function Test-SqlAnswer($q, [string]$srcPath) {
    $tests = @($q.Tests | Where-Object { $_.Input -or $_.Expected })
    $model = [string]$q.Answer
    if ($tests.Count -eq 0 -and $model.Trim()) { $t0 = New-Object ExamRoom.TestCase; $tests = @($t0) }    # no rows: compare the outputs
    $res = @{ Passed = 0; Total = $tests.Count; NotRun = 0; Details = ""; Note = "" }
    if ($tests.Count -eq 0) { $res.Note = "No correct answer or test cases for this question - mark by hand."; return $res }
    if (-not $srcPath -or -not (Test-Path -LiteralPath $srcPath)) { $res.Note = "No answer file in this submission."; return $res }
    $exe = Find-Sqlite
    if (-not $exe) { $res.Note = "Cannot run the tests: this PC needs SQLite (sqlite3.exe - lab-setup installs it)."; return $res }
    $student = [System.IO.File]::ReadAllText($srcPath)
    $det = @()
    for ($i = 0; $i -lt $tests.Count; $i++) {
        $t = $tests[$i]; $check = [string]$t.Input
        if ([string]$t.Expected) { $want = Get-NormalizedOutput $t.Expected }
        elseif ($model.Trim()) {
            $m = Invoke-Sql $exe $q.Setup $model $check $SqliteArgsTest
            if ($m.Err.Trim()) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": YOUR correct answer gives an error - fix it in the exam file:`n" + $m.Err.Trim()); continue }
            # normalize the model answer the SAME way as the student's output (below) - using the Oracle
            # whitespace-collapsing normalizer here made identical SQLite output compare unequal (e.g. 'a  b').
            $want = Get-NormalizedOutput $m.Out
        } else { $res.NotRun++; $det += ("Test " + ($i + 1) + ": no expected output and no correct answer - skipped"); continue }
        $r = Invoke-Sql $exe $q.Setup $student $check $SqliteArgsTest
        if ($r.StartFailed) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": COULD NOT RUN SQLite on this PC"); continue }
        $got = Get-NormalizedOutput $r.Out
        if ((-not $r.TimedOut) -and ($got -ceq $want)) { $res.Passed++; $det += ("Test " + ($i + 1) + ": PASS") }
        else {
            $why = ""; if ($r.TimedOut) { $why = "  (stopped after 20 seconds)" }
            $det += ("Test " + ($i + 1) + ": FAIL" + $why)
            if ($check) { $det += ("   check   : " + (($check -replace "\s+", " ").Trim())) }
            $det += ("   expected: " + ($want -replace "`n", " / "))
            $det += ("   got     : " + ($got -replace "`n", " / "))
            if ($r.Err.Trim()) { foreach ($e in @(($r.Err.Trim() -split "`r?`n") | Where-Object { $_ -match '(?i)error' } | Select-Object -First 3)) { $det += ("   error   : " + $e.Trim()) } }
        }
    }
    $res.Details = $det -join "`r`n"
    $res.Note = ("Passed " + $res.Passed + " of " + $res.Total + " test case(s).")
    if ($res.NotRun -gt 0) { $res.Note += (" " + $res.NotRun + " could not be checked - see the details.") }
    return $res
}

# Oracle output has column padding that varies with value width; for comparison, collapse runs of
# whitespace to one space, trim each line, and drop blank lines - so faculty can type expected output naturally.
function Get-OracleNormalized([string]$s) {
    $lines = @(([string]$s -replace "`r", "") -split "`n" | ForEach-Object { ($_ -replace '\s+', ' ').Trim() } | Where-Object { $_ -ne '' })
    return ($lines -join "`n")
}
# Oracle question: run the student's SQL/PL/SQL on Oracle XE and compare with the correct answer / expected output.
function Test-OracleAnswer($q, [string]$srcPath) {
    $tests = @($q.Tests | Where-Object { $_.Input -or $_.Expected })
    $model = [string]$q.Answer
    if ($tests.Count -eq 0 -and $model.Trim()) { $t0 = New-Object ExamRoom.TestCase; $tests = @($t0) }
    $res = @{ Passed = 0; Total = $tests.Count; NotRun = 0; Details = ""; Note = "" }
    if ($tests.Count -eq 0) { $res.Note = "No correct answer or test cases for this question - mark by hand."; return $res }
    if (-not $srcPath -or -not (Test-Path -LiteralPath $srcPath)) { $res.Note = "No answer file in this submission."; return $res }
    $exe = Find-Sqlplus
    if (-not $exe) { $res.Note = "Cannot run the tests: this PC needs Oracle Database XE (sqlplus). Install it, or mark by hand."; return $res }
    $student = [System.IO.File]::ReadAllText($srcPath)
    $det = @()
    for ($i = 0; $i -lt $tests.Count; $i++) {
        $t = $tests[$i]; $check = [string]$t.Input
        if ([string]$t.Expected) { $want = Get-OracleNormalized $t.Expected }
        elseif ($model.Trim()) {
            $m = Invoke-Oracle $exe $q.Setup $model $check $false
            if (-not $m.Connected) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": Oracle is not reachable on this PC (" + $m.ConnectMsg + ") - mark by hand"); continue }
            if ($m.Err.Trim()) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": YOUR correct answer gives an error - fix it in the exam file:`n" + $m.Err.Trim()); continue }
            $want = Get-OracleNormalized $m.Out
        } else { $res.NotRun++; $det += ("Test " + ($i + 1) + ": no expected output and no correct answer - skipped"); continue }
        $r = Invoke-Oracle $exe $q.Setup $student $check $false
        if ($r.StartFailed) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": COULD NOT RUN sqlplus on this PC"); continue }
        if (-not $r.Connected) { $res.NotRun++; $det += ("Test " + ($i + 1) + ": Oracle is not reachable on this PC (" + $r.ConnectMsg + ") - mark by hand"); continue }
        $got = Get-OracleNormalized $r.Out
        if ((-not $r.TimedOut) -and ($got -ceq $want)) { $res.Passed++; $det += ("Test " + ($i + 1) + ": PASS") }
        else {
            $why = ""; if ($r.TimedOut) { $why = "  (stopped after 40 seconds)" }
            $det += ("Test " + ($i + 1) + ": FAIL" + $why)
            if ($check) { $det += ("   check   : " + (($check -replace "\s+", " ").Trim())) }
            $det += ("   expected: " + ($want -replace "`n", " / "))
            $det += ("   got     : " + ($got -replace "`n", " / "))
            if ($r.Err.Trim()) { foreach ($e in @(($r.Err.Trim() -split "`r?`n") | Where-Object { $_ -match '^(ORA|PLS|SP2)-' } | Select-Object -First 3)) { $det += ("   error   : " + $e.Trim()) } }
        }
    }
    $res.Details = $det -join "`r`n"
    $res.Note = ("Passed " + $res.Passed + " of " + $res.Total + " test case(s).")
    if ($res.NotRun -gt 0) { $res.Note += (" " + $res.NotRun + " could not be checked - see the details.") }
    return $res
}

# Compile + run one answer against the question's test cases (in its own work folder).
function Test-Answer($q, [string]$srcPath, [string]$workDir) {
    $tests = @($q.Tests | Where-Object { $_.Input -or $_.Expected })
    $res = @{ Passed = 0; Total = $tests.Count; NotRun = 0; Details = ""; Note = "" }
    if ($q.Type -eq "text") { $res.Total = 0; $res.Note = "Theory answer - mark by hand."; return $res }
    if ($q.Type -eq "sql") { return (Test-SqlAnswer $q $srcPath) }
    if ($q.Type -eq "oracle") { return (Test-OracleAnswer $q $srcPath) }
    if ($tests.Count -eq 0) { $res.Note = "No test cases for this question - mark by hand."; return $res }
    if (-not $srcPath -or -not (Test-Path -LiteralPath $srcPath)) { $res.Note = "No answer file in this submission."; return $res }
    New-Item -ItemType Directory -Force -Path $workDir | Out-Null
    $file = Split-Path $srcPath -Leaf
    Copy-Item -LiteralPath $srcPath -Destination (Join-Path $workDir $file) -Force
    $run = $null; $missing = ""
    if ($q.Type -eq "java") {
        $javac = Find-Tool @("javac"); $java = Find-Tool @("java")
        if (-not $javac -or -not $java) { $missing = "a Java JDK (javac)" }
        else {
            $r = Invoke-Program $javac $file $workDir "" 60
            if ($r.ExitCode -ne 0) { $res.Note = "Does not compile."; $res.Details = ($r.Out + $r.Err).Trim(); return $res }
            $cls = Get-JavaClass ([System.IO.File]::ReadAllText((Join-Path $workDir $file)))
            if (-not $cls) { $cls = [System.IO.Path]::GetFileNameWithoutExtension($file) }
            $run = @{ Exe = $java; Args = ("-cp . " + $cls) }
        }
    } elseif ($q.Type -eq "c" -or $q.Type -eq "cpp") {
        if ($q.Type -eq "c") { $cc = Find-Tool @("gcc") } else { $cc = Find-Tool @("g++") }
        if (-not $cc) { $missing = "a C/C++ compiler (gcc / g++)" }
        else {
            $r = Invoke-Program $cc ($file + " -o answer.exe") $workDir "" 60
            if ($r.ExitCode -ne 0) { $res.Note = "Does not compile."; $res.Details = ($r.Out + $r.Err).Trim(); return $res }
            $run = @{ Exe = (Join-Path $workDir "answer.exe"); Args = "" }
        }
    } elseif ($q.Type -eq "python") {
        $py = Find-Tool @("py", "python", "python3")
        if (-not $py) { $missing = "Python" } else { $run = @{ Exe = $py; Args = $file } }
    }
    if ($missing) { $res.Note = "Cannot run the tests: this PC needs $missing."; return $res }
    $det = @()
    for ($i = 0; $i -lt $tests.Count; $i++) {
        $t = $tests[$i]
        $r = Invoke-Program $run.Exe $run.Args $workDir (([string]$t.Input) + "`n") 10
        if ($r.StartFailed) {
            # Windows (e.g. Smart App Control) sometimes refuses a freshly compiled program on the first try
            Start-Sleep -Milliseconds 1500
            $r = Invoke-Program $run.Exe $run.Args $workDir (([string]$t.Input) + "`n") 10
        }
        if ($r.StartFailed) {
            # NOT the student's fault: do not count it as a failed test
            $res.NotRun++
            $det += ("Test " + ($i + 1) + ": COULD NOT RUN on this PC (" + (($r.Err -split "`r?`n")[0] -replace '^Exception calling "Start" with "1" argument\(s\): ', '') + ")")
            continue
        }
        $got = Get-NormalizedOutput $r.Out; $want = Get-NormalizedOutput $t.Expected
        $ok = (-not $r.TimedOut) -and ($got -ceq $want)
        if ($ok) {
            $res.Passed++
            # output-only grading PASSes this, but flag a non-zero exit so the faculty can see the program
            # crashed/threw AFTER printing the right output and judge it by hand.
            $flag = ""
            if ($r.ExitCode -ne 0) { $flag = "  (NOTE: output matched but the program exited with code " + $r.ExitCode + " - it may have crashed after printing; check by hand)" }
            $det += ("Test " + ($i + 1) + ": PASS" + $flag)
        }
        else {
            $why = ""
            if ($r.TimedOut) { $why = "  (stopped after 10 seconds - endless loop or waiting for input?)" }
            $det += ("Test " + ($i + 1) + ": FAIL" + $why)
            $det += ("   input   : " + (([string]$t.Input) -replace "`r?`n", " / "))
            $det += ("   expected: " + ($want -replace "`n", " / "))
            $det += ("   got     : " + ($got -replace "`n", " / "))
            if ($r.Err.Trim()) { $det += ("   errors  : " + (($r.Err.Trim() -split "`r?`n")[0])) }
        }
    }
    $res.Details = $det -join "`r`n"
    $res.Note = ("Passed " + $res.Passed + " of " + $res.Total + " test case(s).")
    if ($res.NotRun -gt 0) {
        $res.Note = ("Passed " + $res.Passed + " of " + $res.Total + " test case(s); " + $res.NotRun + " could NOT run on this PC (Windows blocked the program) - mark this answer by hand or run the tests again.")
    }
    return $res
}

function Get-MarksFilePath([string]$folder) { return (Join-Path $folder ("marks_" + ((($script:Exam.SubjectCode + " " + $script:Exam.Title) -replace '[^A-Za-z0-9]+', '_').Trim('_')) + ".json")) }

# All submission files in a folder AND its sub-folders (faculty often collect whole student-room
# folders). The same file collected twice (identical content) is counted once.
function Find-SubmissionFiles([string]$folder) {
    $all = @(Get-ChildItem -LiteralPath $folder -File -Recurse -ErrorAction SilentlyContinue |
             Where-Object { $_.Name -like "*.examsub" -or $_.Name -like "*_submission.zip" } |
             Where-Object { $_.FullName -notlike "*\evaluations\*" } | Sort-Object Name, FullName)
    # a sealed copy of the same student makes an older plain zip of the same room unnecessary - keep both, the list flags duplicates
    $seen = @{}; $out = @()
    foreach ($f in $all) {
        $h = (Get-FileHash -Algorithm SHA256 -LiteralPath $f.FullName).Hash
        if (-not $seen.ContainsKey($h)) { $seen[$h] = $true; $out += $f }
    }
    return ,$out
}
# Student exam rooms in the folder that were NOT submitted yet (room still there, no sealed file).
function Find-UnsubmittedRooms([string]$folder) {
    $rooms = @()
    foreach ($s in @(Get-ChildItem -LiteralPath $folder -Recurse -Filter "ExamRoom.ps1" -File -ErrorAction SilentlyContinue)) {
        $d = $s.DirectoryName
        if (@(Get-ChildItem -LiteralPath $d -Filter "*.examsub" -File -ErrorAction SilentlyContinue).Count -eq 0) {
            $who = ""
            $stf = Join-Path $d "Room_Data\.state.json"
            if (Test-Path -LiteralPath $stf) { try { $sj = [System.IO.File]::ReadAllText($stf) | ConvertFrom-Json; if ($sj.Enroll) { $who = " (student " + $sj.Enroll + ")" } } catch { } }
            $rooms += ($d + $who)
        }
    }
    return ,$rooms
}

# The receipt code of a submitted file: the first 16 hex digits of its SHA-256 fingerprint in groups
# of 4. The exam room shows the student the same code when the file is sealed - matching codes prove
# that the file being marked is byte for byte the file that was submitted.
function Get-ReceiptCode([string]$sha256) {
    if (-not $sha256 -or $sha256.Length -lt 16) { return "" }
    return (($sha256.ToUpper().Substring(0, 16) -split '(?<=\G.{4})(?=.)') -join "-")
}

# Read every sealed *.examsub (and older *_submission.zip) in a folder into evaluation records.
# $rsa = the exam's private key (needed for sealed files).
function Load-Submissions([string]$folder, $rsa = $null) {
    $list = New-Object System.Collections.ArrayList
    if (-not $script:EvalTemp) { $script:EvalTemp = Join-Path ([System.IO.Path]::GetTempPath()) ("ExamEval_" + [System.Guid]::NewGuid().ToString("N")) }
    $saved = $null; $mfPath = Get-MarksFilePath $folder
    if (Test-Path -LiteralPath $mfPath) { try { $saved = [System.IO.File]::ReadAllText($mfPath) | ConvertFrom-Json } catch { } }
    $labels = Get-QLabels
    $expectSha = ""; $expectRoom = ""; if ($script:Exam.LastGenerated) { $expectSha = [string]$script:Exam.LastGenerated.ExamSha256; try { $expectRoom = [string]$script:Exam.LastGenerated.RoomSha256 } catch { } }
    $files = Find-SubmissionFiles $folder
    $n = 0
    foreach ($z in $files) {
        $n++
        $dir = Join-Path $script:EvalTemp ($n.ToString("000") + "_" + [System.IO.Path]::GetFileNameWithoutExtension($z.Name))
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
        $problem = ""; $hdr = $null
        if ($z.Extension -eq ".examsub") {
            if (-not $rsa) { $problem = "sealed - this exam has no key to open it" }
            else {
                $u = Unprotect-Package $z.FullName $rsa
                $hdr = $u.Header
                if ($u.Ok) {
                    $tmpZip = Join-Path $script:EvalTemp ($z.BaseName + ".zip")
                    New-Item -ItemType Directory -Force -Path $script:EvalTemp | Out-Null
                    [System.IO.File]::WriteAllBytes($tmpZip, $u.ZipBytes)
                    try { Expand-Archive -LiteralPath $tmpZip -DestinationPath $dir -Force } catch { $problem = "damaged inside" }
                    Remove-Item -LiteralPath $tmpZip -Force -ErrorAction SilentlyContinue
                } else { $problem = $u.Error }
            }
        } else {
            try { Expand-Archive -LiteralPath $z.FullName -DestinationPath $dir -Force } catch { $problem = "the zip is damaged" }
        }
        $mf = $null; $mfFile = Join-Path $dir "manifest.json"
        if (-not $problem -and (Test-Path -LiteralPath $mfFile)) { try { $mf = [System.IO.File]::ReadAllText($mfFile) | ConvertFrom-Json } catch { } }
        $st = @{ Zip = $z.FullName; Dir = $dir; Enroll = ""; Name = ""; SubmittedAt = ""; Terminated = $false; Violations = 0; ExamCheck = ""; Log = @()
                 Problem = $problem; Final = $false; Collected = $false; Parts = (New-Object System.Collections.ArrayList)
                 Sha256 = ""; Receipt = "" }
        try { $st.Sha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $z.FullName).Hash.ToUpper(); $st.Receipt = Get-ReceiptCode $st.Sha256 } catch { }
        if ($hdr) { $st.Enroll = [string]$hdr.Enroll; $st.Name = [string]$hdr.Name; $st.SubmittedAt = [string]$hdr.SubmittedAt }
        if ($problem -like "TAMPERED*") { $st.ExamCheck = "TAMPERED" }
        if ($mf) {
            try { $st.Final = [bool]$mf.Final; $st.Collected = [bool]$mf.CollectedByFaculty } catch { }
            $st.Enroll = [string]$mf.Enroll; $st.Name = [string]$mf.Name; $st.SubmittedAt = [string]$mf.SubmittedAt
            try { $st.Terminated = [bool]$mf.Terminated } catch { }
            try { $st.Violations = [int]$mf.FocusViolations } catch { }
            if (-not $mf.ExamSha256) { $st.ExamCheck = "unknown" }
            elseif (-not $expectSha) { $st.ExamCheck = "not checked" }
            elseif ($mf.ExamSha256 -eq $expectSha) { $st.ExamCheck = "OK" }
            else { $st.ExamCheck = "DIFFERENT" }
            # the room program itself changed (a student edited ExamRoom.ps1)?
            # (a missing fingerprint counts too: every room of this exam sends one, so an empty one means its line was removed)
            try { if ($expectRoom -and ([string]$mf.RoomSha256) -ne $expectRoom) { $st.ExamCheck = "DIFFERENT"; $st.RoomChanged = $true } } catch { $st.ExamCheck = "DIFFERENT"; $st.RoomChanged = $true }
            try { if ($expectSha -and -not $mf.ExamSha256) { $st.ExamCheck = "DIFFERENT"; $st.RoomChanged = $true } } catch { }
        }
        if (-not $st.Enroll) { $st.Enroll = ($z.BaseName -split '_')[0] }
        $logFile = Join-Path $dir "focus_violations.log"
        if (Test-Path -LiteralPath $logFile) { $st.Log = @(Get-Content -LiteralPath $logFile | Where-Object { $_ -match "left the exam|faculty unlocked|NOTICE:" }) }
        if ($st.Log | Where-Object { $_ -match 'exam\.json had been CHANGED' }) { $st.ExamCheck = "DIFFERENT"; $st.JsonTampered = $true }
        # rooms of an exam with a key only ever make SEALED .examsub files: a plain zip could be hand-made by the student
        if ($z.Extension -ne ".examsub" -and $script:Exam.KeyPublic) { $st.ExamCheck = "NOT SEALED"; $st.Unsealed = $true }
        # saved marks belong to readable submissions only (a damaged/tampered copy with the same number gets none)
        $sv = $null; if ($saved -and $saved.Students -and -not $problem) { $sv = $saved.Students.($st.Enroll) }
        for ($i = 0; $i -lt $script:Exam.Questions.Count; $i++) {
            $q = $script:Exam.Questions[$i]
            $fe = $null; if ($mf) { $fe = @($mf.Files) | Where-Object { $_.Id -eq ("Q" + ($i + 1)) } | Select-Object -First 1 }
            $path = $null; $code = "(no answer file in this submission)"; $integrity = ""
            if ($st.Problem) { $code = "(this submission cannot be opened: " + $st.Problem + ")" }
            if ($q.Type -eq "pyjava" -and (-not $fe -or -not $fe.File)) { $code = "(not attempted - the student did not choose Python or Java)" }
            if ($fe -and $fe.File) {
                $path = Join-Path $dir ([string]$fe.File)
                if (Test-Path -LiteralPath $path) {
                    $code = [System.IO.File]::ReadAllText($path)
                    if ($fe.Sha256 -and ((Get-FileHash -Algorithm SHA256 -LiteralPath $path).Hash.ToLower() -ne [string]$fe.Sha256)) { $integrity = "WARNING: this answer does not match its submitted fingerprint (changed after submitting)." }
                } else { $path = $null }
            }
            $effType = $q.Type
            if ($q.Type -eq "pyjava") { if ($fe -and $fe.Type -and $fe.Type -ne "pyjava") { $effType = [string]$fe.Type } }   # grade in the language the student actually chose
            $part = @{ Index = $i; Label = $labels[$i]; Title = (Get-QShortTitle $q 60); Type = $effType; Max = [int]$q.Marks; Path = $path; Code = $code
                       Integrity = $integrity; TestNote = ""; Details = ""; Passed = $null; Total = $null; Suggested = ""; Marks = ""; Remark = "" }
            if ($sv) {
                $m = @($sv.Marks); $rk = @($sv.Remarks)
                if ($i -lt $m.Count -and $null -ne $m[$i] -and "$($m[$i])" -ne "") { $part.Marks = [string]$m[$i] }
                if ($i -lt $rk.Count -and $rk[$i]) { $part.Remark = [string]$rk[$i] }
            }
            [void]$st.Parts.Add($part)
        }
        [void]$list.Add($st)
    }
    # the same enrollment number in more than one file (two files from one student, a copied or tampered file):
    # flag them - marks are kept per enrollment number
    $groups = $list | Group-Object { $_.Enroll } | Where-Object { $_.Count -gt 1 }
    foreach ($g in $groups) { foreach ($st in $g.Group) { $st.Duplicate = $true } }
    return ,$list
}
function Get-StudentTotal($st) {
    $t = 0; $done = $true
    foreach ($p in $st.Parts) { $v = 0; if ([int]::TryParse([string]$p.Marks, [ref]$v)) { $t += $v } else { $done = $false } }
    return @{ Total = $t; Done = $done }
}
function Run-StudentTests($st) {
    if ($st.Problem) { return }          # sealed file could not be opened - nothing to run
    foreach ($p in $st.Parts) {
        $q = $script:Exam.Questions[$p.Index]
        $r = Test-Answer $q $p.Path (Join-Path $st.Dir ("_run_" + $p.Index))
        $p.TestNote = $r.Note; $p.Details = $r.Details
        if ($r.Total -gt 0 -and $r.Note -like "Passed*" -and $r.NotRun -eq 0) {
            $p.Passed = $r.Passed; $p.Total = $r.Total
            $p.Suggested = [string][Math]::Round($p.Max * $r.Passed / $r.Total)
        } elseif ($r.NotRun -gt 0) {
            $p.Passed = $r.Passed; $p.Total = $r.Total; $p.Suggested = ""      # incomplete run: no suggestion
        } elseif ($r.Note -eq "Does not compile.") { $p.Passed = 0; $p.Total = @($q.Tests | Where-Object { $_.Input -or $_.Expected }).Count; $p.Suggested = "0" }
        else { $p.Suggested = "" }
        # fill in the suggestion only where the faculty has not typed marks yet
        if ($p.Suggested -ne "" -and -not $p.Marks) { $p.Marks = $p.Suggested }
    }
}
# Save all marks (so work is never lost) and write each fully-marked student's evaluation sheet into
# <folder>\evaluations\  - marks stay with the faculty; they are never put into a student's file.
function Save-AllMarks($students, [string]$folder) {
    $evalDir = Join-Path $folder "evaluations"
    if (-not (Test-Path -LiteralPath $evalDir)) { New-Item -ItemType Directory -Path $evalDir | Out-Null }
    $o = [ordered]@{ Exam = $script:Exam.Title; SubjectCode = $script:Exam.SubjectCode; SavedAt = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss"); Students = [ordered]@{} }
    $written = 0
    foreach ($st in $students) {
        if ($st.Problem) { continue }        # unreadable/tampered file: nothing to mark, and it must not overwrite the genuine one
        $o.Students[$st.Enroll] = [ordered]@{ Name = $st.Name; Marks = @($st.Parts | ForEach-Object { $_.Marks }); Remarks = @($st.Parts | ForEach-Object { $_.Remark })
                                              Receipt = $st.Receipt; Sha256 = $st.Sha256; File = (Split-Path $st.Zip -Leaf) }
        $tt = Get-StudentTotal $st
        if (-not $tt.Done) { continue }
        $max = 0; foreach ($p in $st.Parts) { $max += $p.Max }
        $lines = @(("EVALUATION - " + $script:Exam.Title))
        if ($script:Exam.SubjectCode) { $lines += ("Subject code : " + $script:Exam.SubjectCode) }
        $lines += @(("Student : " + $st.Name + " (" + $st.Enroll + ")"), ("Submitted at : " + $st.SubmittedAt), ("Evaluated at : " + (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")),
                    ("File evaluated : " + (Split-Path $st.Zip -Leaf)), ("Receipt code : " + $st.Receipt), ("SHA-256 : " + $st.Sha256),
                    "-----------------------------------------------")
        foreach ($p in $st.Parts) {
            $extra = ""; if ($null -ne $p.Total -and $p.Total -gt 0) { $extra = "   [tests " + $p.Passed + "/" + $p.Total + "]" }
            $lines += ("  " + $p.Label + " : " + $p.Marks + " / " + $p.Max + $extra + "   " + $p.Remark)
        }
        $lines += @("-----------------------------------------------", ("TOTAL : " + $tt.Total + " / " + $max))
        if ($st.Terminated) { $lines += "NOTE: this exam was LOCKED for leaving the exam window." }
        if ($st.Violations -gt 0) { $lines += ("Window exits recorded: " + $st.Violations) }
        $text = ($lines -join "`r`n") + "`r`n"
        [System.IO.File]::WriteAllText((Join-Path $evalDir ($st.Enroll + "_evaluation.txt")), $text, $Utf8NoBom)
        $written++
    }
    # write the class marks atomically (temp file + swap) so a disk-full or crash mid-write can never truncate
    # and destroy the existing marks JSON - the only saved copy of the whole class's grades. Replace also keeps
    # the previous version as a .bak.
    $marksPath = Get-MarksFilePath $folder
    $marksTmp = $marksPath + ".tmp"
    [System.IO.File]::WriteAllText($marksTmp, ($o | ConvertTo-Json -Depth 6), $Utf8NoBom)
    if (Test-Path -LiteralPath $marksPath) { [System.IO.File]::Replace($marksTmp, $marksPath, ($marksPath + ".bak")) } else { [System.IO.File]::Move($marksTmp, $marksPath) }
    # keep the common class marks sheet up to date (one row per student)
    $script:ClassSheetError = ""
    try { Export-MarksSheet $students (Get-ClassSheetPath $folder) }
    catch { $script:ClassSheetError = "The class marks sheet could not be updated - is it open in Excel? Close it and click 'Save marks' again." }
    return $written
}
# The common marks sheet of the whole class, kept next to the submissions.
function Get-ClassSheetPath([string]$folder) { return (Join-Path $folder (((($script:Exam.SubjectCode + " " + $script:Exam.Title) -replace '[^A-Za-z0-9]+', '_').Trim('_')) + "_marks.csv")) }
# One CSV for ALL students (one row each) - no remarks column.
function Export-MarksSheet($students, [string]$path) {
    $rows = @()
    foreach ($st in $students) {
        $r = [ordered]@{ "Enrollment" = $st.Enroll; "Name" = $st.Name }
        $max = 0
        foreach ($p in $st.Parts) { $r[($p.Label + " (" + $p.Max + ")")] = $p.Marks; $max += $p.Max }
        $tt = Get-StudentTotal $st
        $r["Total"] = $tt.Total; $r["Out of"] = $max
        $r["Status"] = $(if ($st.Problem) { "ERROR - " + $st.Problem } elseif ($st.Terminated -and $st.Collected) { "Collected by faculty (locked - violation)" } elseif ($st.Terminated) { "LOCKED (violation)" } elseif ($st.Collected) { "Collected by faculty" } elseif ($st.Final) { "Final submission" } else { "Submitted" })
        $r["Window exits"] = $st.Violations
        $r["Fully marked"] = $(if ($tt.Done) { "Yes" } else { "No" })
        $r["Receipt code"] = $st.Receipt
        $r["SHA-256 of the file"] = $st.Sha256
        $rows += [pscustomobject]$r
    }
    $rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8     # UTF-8 with BOM: Excel shows names correctly
}

[xml]$EvalXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Evaluate submissions" Width="1320" Height="840" MinWidth="1120" MinHeight="620"
        WindowStartupLocation="CenterOwner" FontFamily="Segoe UI" FontSize="13" Background="#F1F5F9" Foreground="#0F172A">
  <Window.Resources>
$UiStyles
  </Window.Resources>
  <DockPanel>
    <Border DockPanel.Dock="Top" Padding="18,12">
      <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1E1B4B" Offset="0"/><GradientStop Color="#5B21B6" Offset="1"/></LinearGradientBrush></Border.Background>
      <DockPanel>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,24,0">
          <Border Width="38" Height="38" CornerRadius="9" Background="#7C3AED" Margin="0,0,12,0">
            <TextBlock Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="20" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <TextBlock x:Name="evTitle" Text="Evaluate submissions" Foreground="White" FontSize="17" FontWeight="SemiBold" VerticalAlignment="Center"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="evChoose" Style="{StaticResource Ghost}" Tag="&#xE8E5;" Content="Choose submissions" ToolTip="Pick a student's .examsub file - every submission in that folder (and its sub-folders) is opened"/>
          <Button x:Name="evChooseFolder" Style="{StaticResource Ghost}" Tag="&#xE838;" Content="Folder..." ToolTip="Open a whole folder of submissions or collected exam-room folders"/>
          <Button x:Name="evRunAll" Style="{StaticResource Ghost}" Tag="&#xE768;" Content="Run tests for ALL students"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
          <Button x:Name="evSave" Style="{StaticResource Success}" Tag="&#xE74E;" Content="Save marks"/>
          <Button x:Name="evCsv" Style="{StaticResource Ghost}" Tag="&#xE896;" Content="Export marks sheet" Margin="0" ToolTip="Save a copy of the class marks sheet (Excel CSV)"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E8F0" BorderThickness="0,1,0,0" Padding="18,7"><TextBlock x:Name="evStatus" Foreground="#475569" Text="Click 'Choose submissions' and pick a student's .examsub file - or drag the file or its folder onto this window."/></Border>
    <Grid Margin="16">
      <Grid.ColumnDefinitions><ColumnDefinition x:Name="evLeftCol" Width="610"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <GroupBox Header="Students" Grid.Column="0">
        <DataGrid x:Name="evStudents" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Single" HeadersVisibility="Column"
                  GridLinesVisibility="Horizontal" CanUserAddRows="False">
          <DataGrid.Columns>
            <DataGridTextColumn Header="Enrollment" Binding="{Binding Enrollment}" Width="105"/>
            <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*"/>
            <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="140"/>
            <DataGridTextColumn Header="Exits" Binding="{Binding Exits}" Width="50"/>
            <DataGridTextColumn Header="Exam" Binding="{Binding Exam}" Width="78"/>
            <DataGridTextColumn Header="Marks" Binding="{Binding Marks}" Width="62"/>
          </DataGrid.Columns>
        </DataGrid>
      </GroupBox>
      <GroupBox x:Name="evStudentBox" Header="Student" Grid.Column="2" IsEnabled="False">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
            <RowDefinition Height="3*"/><RowDefinition Height="Auto"/><RowDefinition Height="2*"/><RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>
          <TextBlock x:Name="evInfo" Grid.Row="0" TextWrapping="Wrap" Margin="0,0,0,8" Foreground="#334155"/>
          <DockPanel Grid.Row="1" Margin="0,0,0,8">
            <Button x:Name="evRunOne" DockPanel.Dock="Right" Style="{StaticResource Primary}" Tag="&#xE768;" Content="Run tests for this student" Margin="10,0,0,0" VerticalAlignment="Top"/>
            <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="8" Background="#F8FAFC" Padding="4">
              <ListBox x:Name="evParts" Height="124"/>
            </Border>
          </DockPanel>
          <DockPanel Grid.Row="2" Margin="0,2,0,4" LastChildFill="False">
            <TextBlock x:Name="evAnswerLbl" FontWeight="SemiBold" Foreground="#334155" Text="Answer" VerticalAlignment="Center"/>
            <Button x:Name="evRunCode" DockPanel.Dock="Right" Style="{StaticResource Violet}" Tag="&#xE756;" Content="Run code  (F5)" Margin="0" Padding="12,4"
                    ToolTip="Compile and run this answer next to the code - type the program's input yourself"/>
          </DockPanel>
          <Grid Grid.Row="3">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*" MinWidth="200"/><ColumnDefinition x:Name="evRunGap" Width="0"/><ColumnDefinition x:Name="evRunCol" Width="0"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
            <Border Grid.Column="0" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="6" Background="#F8FAFC" ClipToBounds="True">
              <DockPanel>
                <Border DockPanel.Dock="Left" Background="#EEF2F7" BorderBrush="#E2E8F0" BorderThickness="0,0,1,0">
                  <ScrollViewer x:Name="evGutterScroll" VerticalScrollBarVisibility="Hidden" HorizontalScrollBarVisibility="Disabled" Focusable="False">
                    <TextBlock x:Name="evGutter" FontFamily="Consolas" FontSize="13" Padding="8,3,6,40" Foreground="#94A3B8" TextAlignment="Right"/>
                  </ScrollViewer>
                </Border>
                <TextBox x:Name="evAnswer" Style="{x:Null}" BorderThickness="0" Padding="4,2,2,2" IsReadOnly="True" IsReadOnlyCaretVisible="True"
                         FontFamily="Consolas" FontSize="13" Background="#F8FAFC" Foreground="#0F172A"
                         HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" TextWrapping="NoWrap"/>
              </DockPanel>
            </Border>
            <Border x:Name="evErrBar" Grid.Row="1" Grid.Column="0" Background="#FEF2F2" BorderBrush="#FECACA" BorderThickness="1" CornerRadius="6" Padding="10,5" Margin="0,6,0,0" Visibility="Collapsed">
              <DockPanel>
                <Button x:Name="evNextErr" DockPanel.Dock="Right" Content="Next error  (Ctrl+E)" Margin="8,0,0,0" Padding="10,2" FontSize="12"/>
                <TextBlock x:Name="evErrText" Foreground="#B91C1C" TextWrapping="Wrap" VerticalAlignment="Center" FontFamily="Consolas" FontSize="12"/>
              </DockPanel>
            </Border>
            <GridSplitter Grid.Column="1" Grid.RowSpan="2" Width="10" HorizontalAlignment="Stretch" Background="Transparent" ResizeBehavior="PreviousAndNext" Cursor="SizeWE"/>
            <Border x:Name="evRunPane" Grid.Column="2" Grid.RowSpan="2" Background="#0B1220" BorderBrush="#1E293B" BorderThickness="1" CornerRadius="6" Visibility="Collapsed">
              <DockPanel>
                <DockPanel DockPanel.Dock="Top" Margin="12,7,8,6" LastChildFill="False">
                  <TextBlock Text="OUTPUT" Foreground="#7AA2F7" FontWeight="Bold" FontSize="12" VerticalAlignment="Center"/>
                  <Border x:Name="evRunChip" Background="#1E293B" CornerRadius="9" Padding="9,1" Margin="10,0,0,0" VerticalAlignment="Center">
                    <TextBlock x:Name="evRunState" Text="ready" Foreground="#9AA4B5" FontSize="11.5"/>
                  </Border>
                  <Button x:Name="evRunHide" DockPanel.Dock="Right" Content="Hide" Margin="6,0,0,0" Padding="9,2" FontSize="12" Background="#1E293B" BorderBrush="#334155" Foreground="#CBD5E1" ToolTip="Hide the output pane (F4)"/>
                  <Button x:Name="evRunStop" DockPanel.Dock="Right" Content="Stop  (Ctrl+C)" Margin="6,0,0,0" Padding="9,2" FontSize="12" Background="#3A1D27" BorderBrush="#7F1D1D" Foreground="#FCA5A5" IsEnabled="False"/>
                  <Button x:Name="evRunAgain" DockPanel.Dock="Right" Content="Run again" Padding="9,2" Margin="0" FontSize="12" Background="#1E293B" BorderBrush="#334155" Foreground="#CBD5E1"/>
                </DockPanel>
                <Border DockPanel.Dock="Bottom" Background="#111A2E" BorderBrush="#1E293B" BorderThickness="0,1,0,0" Padding="10,6" CornerRadius="0,0,6,6">
                  <DockPanel>
                    <TextBlock Text="input &#x203A;" Foreground="#7DD3A8" FontFamily="Consolas" FontSize="13" VerticalAlignment="Center" Margin="0,0,8,0"/>
                    <Button x:Name="evRunEof" DockPanel.Dock="Right" Content="End input" Margin="8,0,0,0" Padding="8,1" FontSize="11.5" Background="#1E293B" BorderBrush="#334155" Foreground="#9AA4B5" ToolTip="Tell the program there is no more input (Ctrl+Z)"/>
                    <TextBox x:Name="evRunInput" Style="{x:Null}" Background="Transparent" BorderThickness="0" Foreground="#E6E9EF" CaretBrush="#E6E9EF"
                             FontFamily="Consolas" FontSize="13" VerticalContentAlignment="Center" IsEnabled="False"/>
                  </DockPanel>
                </Border>
                <RichTextBox x:Name="evRunOut" Style="{x:Null}" IsReadOnly="True" IsReadOnlyCaretVisible="False" Background="Transparent" BorderThickness="0"
                             Foreground="#E6E9EF" FontFamily="Consolas" FontSize="13" Padding="8,2,8,6" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"/>
              </DockPanel>
            </Border>
          </Grid>
          <TextBlock Grid.Row="4" FontWeight="SemiBold" Foreground="#334155" Text="Test results" Margin="0,10,0,4"/>
          <TextBox x:Name="evTests" Grid.Row="5" IsReadOnly="True" FontFamily="Consolas" FontSize="12" Background="#F8FAFC"
                   HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" TextWrapping="NoWrap"/>
          <Grid Grid.Row="6" Margin="0,12,0,0">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="Auto"/><ColumnDefinition Width="70"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <TextBlock Grid.Column="0" Text="Marks " FontWeight="SemiBold" VerticalAlignment="Center"/>
            <TextBox x:Name="evMarks" Grid.Column="1" FontSize="14" FontWeight="SemiBold"/>
            <TextBlock x:Name="evMax" Grid.Column="2" Text=" / 0" VerticalAlignment="Center" Margin="0,0,10,0" FontSize="14"/>
            <Button x:Name="evUseSuggested" Grid.Column="3" Tag="&#xE8FB;" Content="Use suggested"/>
            <TextBlock Grid.Column="4" Text="Remark " FontWeight="SemiBold" VerticalAlignment="Center" Margin="8,0,0,0"/>
            <TextBox x:Name="evRemark" Grid.Column="5"/>
          </Grid>
        </Grid>
      </GroupBox>
    </Grid>
  </DockPanel>
</Window>
"@

function Get-EvRows {
    $rows = @()
    foreach ($st in $script:EvList) {
        $tt = Get-StudentTotal $st; $max = 0; foreach ($p in $st.Parts) { $max += $p.Max }
        $mk = [string]$tt.Total + " / " + $max; if (-not $tt.Done) { $mk += " *" }
        $status = "Submitted"
        if ($st.Terminated -and $st.Collected) { $status = "Collected (locked)" }
        elseif ($st.Terminated) { $status = "LOCKED" } elseif ($st.Collected) { $status = "Collected" } elseif ($st.Final) { $status = "Final" }
        if ($st.Duplicate) { $status = "DUPLICATE" }
        if ($st.Problem) { $status = "ERROR" }
        $rows += [pscustomobject]@{ Enrollment = $st.Enroll; Name = $st.Name; Status = $status; Exits = $st.Violations; Exam = $st.ExamCheck; Marks = $mk }
    }
    return ,$rows
}
function Refresh-EvStudents {
    $sel = $evStudents.SelectedIndex
    $script:EvLoading = $true
    try { $evStudents.ItemsSource = (Get-EvRows); if ($sel -ge 0 -and $sel -lt $script:EvList.Count) { $evStudents.SelectedIndex = $sel } }
    finally { $script:EvLoading = $false }
}
function Format-EvPart($p) {
    $t = $p.Title; if ($t.Length -gt 34) { $t = $t.Substring(0, 31) + "..." }
    $s = "{0,-7} {1,-34}  ({2} marks)" -f $p.Label, $t, $p.Max
    if ($null -ne $p.Total -and $p.Total -gt 0) { $s += "   tests " + $p.Passed + "/" + $p.Total }
    if ($p.Marks -ne "") { $s += "   -> " + $p.Marks } else { $s += "   -> not marked" }
    return $s
}
function Show-EvStudent {
    $i = $evStudents.SelectedIndex
    $script:EvLoading = $true
    try {
        $evParts.Items.Clear()
        if ($i -lt 0 -or $i -ge $script:EvList.Count) { $evStudentBox.IsEnabled = $false; $evInfo.Text = ""; $evAnswer.Text = ""; $evTests.Text = ""; return }
        $st = $script:EvList[$i]
        $evStudentBox.IsEnabled = $true
        $evStudentBox.Header = ("Student: " + $st.Name + " (" + $st.Enroll + ")")
        $info = @("Submitted at " + $st.SubmittedAt)
        if ($st.Receipt) { $info += ("Receipt code " + $st.Receipt) }
        if ($st.Problem) { $info += ("CANNOT OPEN THIS SUBMISSION: " + $st.Problem) }
        if ($st.Duplicate) { $info += ("WARNING: more than one file has enrollment " + $st.Enroll + " - check which one is genuine (file: " + (Split-Path $st.Zip -Leaf) + ")") }
        if ($st.Final) { $info += "final submission (sealed)" }
        if ($st.Collected) { $info += "collected by the faculty on the student's PC" }
        if ($st.Terminated) { $info += "LOCKED for leaving the exam window - answers may be partial" }
        $info += ("window exits recorded: " + $st.Violations)
        if ($st.Unsealed) { $info += "WARNING: NOT SEALED - rooms of this exam only make sealed .examsub files; this plain zip could have been made or edited by the student" }
        if ($st.JsonTampered) { $info += "WARNING: the student CHANGED exam.json on their PC (the room refused it - see the log below)" }
        if ($st.RoomChanged) { $info += "WARNING: the exam room program was CHANGED on the student's PC - possible cheating" }
        if ($st.ExamCheck -eq "DIFFERENT" -and -not $st.JsonTampered -and -not $st.RoomChanged) { $info += "WARNING: exam files differ from the room you generated last - changed on the student's PC, or an older copy of this exam" }
        elseif ($st.ExamCheck -eq "OK") { $info += "exam version: matches" }
        $txt = $info -join "   |   "
        if ($st.Log.Count) { $txt += "`r`n" + (($st.Log | Select-Object -First 6) -join "`r`n") }
        $evInfo.Text = $txt
        foreach ($p in $st.Parts) { $it = New-Object System.Windows.Controls.ListBoxItem; $it.Content = Format-EvPart $p; $it.FontFamily = "Consolas"; [void]$evParts.Items.Add($it) }
    } finally { $script:EvLoading = $false }
    $evParts.SelectedIndex = 0
}
function Show-EvPart {
    $si = $evStudents.SelectedIndex; $pi = $evParts.SelectedIndex
    if ($si -lt 0 -or $pi -lt 0) { return }
    $p = $script:EvList[$si].Parts[$pi]
    $script:EvLoading = $true
    try {
        $tn = $TypeNames[[Math]::Max(0, [Array]::IndexOf($TypeCodes, $p.Type))]
        $evAnswerLbl.Text = ("Answer  -  " + $p.Label + "  (" + $tn + ")")
        $evAnswer.Text = $p.Code
        if ($script:EvRun) {
            Reset-EvRun; Update-EvGutter
            $evRunCode.IsEnabled = ($p.Type -ne "text" -and $p.Path -and -not $script:EvList[$si].Problem)
        }
        $t = @()
        if ($p.Integrity) { $t += $p.Integrity; $t += "" }
        if ($p.TestNote) { $t += $p.TestNote } elseif ($p.Type -ne "text") { $t += "Tests not run yet - click 'Run tests for this student'." } else { $t += "Theory answer - mark by hand." }
        if ($p.Details) { $t += ""; $t += $p.Details }
        if ($p.Suggested -ne "") { $t += ""; $t += ("Suggested marks: " + $p.Suggested + " / " + $p.Max) }
        $evTests.Text = $t -join "`r`n"
        $evMarks.Text = $p.Marks; $evMax.Text = " / " + $p.Max; $evRemark.Text = $p.Remark
        $evUseSuggested.IsEnabled = ($p.Suggested -ne "")
    } finally { $script:EvLoading = $false }
}
function Set-EvStatus([string]$s) { $evStatus.Text = $s; $script:EvWin.Dispatcher.Invoke([Action]{ }, [System.Windows.Threading.DispatcherPriority]::Background) }
# The exam's private key, unlocked once per Evaluate window with the faculty password.
function Get-EvKey {
    if ($script:EvRsa) { return $script:EvRsa }
    if (-not $script:Exam.KeyPrivate) { return $null }
    $pw = Get-FacultyPassword "Type the faculty password to open the students' sealed submissions."
    if (-not $pw) { return $null }
    $xml = Unprotect-WithPassword $script:Exam.KeyPrivate $pw
    if (-not $xml) { [void](Show-Msg "The key of this exam could not be opened." "Error"); return $null }
    $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider; $rsa.PersistKeyInCsp = $false; $rsa.FromXmlString($xml)
    $script:EvRsa = $rsa
    return $rsa
}
# ---------------- Evaluate: run one answer next to its code (like F5 in the exam room) ----------------
# A small background reader streams the program's output (also prompts without a newline) into the
# output pane; what the evaluator types in the input line goes to the program. The student's file is
# never changed: it is compiled and run from a copy.
$EvRunLimitSec = 120
function Initialize-EvRunner {
    if ('ExamRun.Runner' -as [type]) { return $true }
    try {
        Add-Type -ErrorAction Stop -TypeDefinition @'
using System; using System.Diagnostics; using System.IO; using System.Text; using System.Threading;
namespace ExamRun {
    public class Runner {
        private Process p; private readonly StringBuilder buf = new StringBuilder(); private readonly object lk = new object();
        public string Error = "";
        public bool Start(string exe, string args, string dir) {
            ProcessStartInfo psi = new ProcessStartInfo(exe, args);
            psi.WorkingDirectory = dir; psi.UseShellExecute = false; psi.CreateNoWindow = true;
            psi.RedirectStandardInput = true; psi.RedirectStandardOutput = true; psi.RedirectStandardError = true;
            psi.EnvironmentVariables["PYTHONUNBUFFERED"] = "1";
            try { p = Process.Start(psi); } catch (Exception e) { Error = e.Message; return false; }
            Pump(p.StandardOutput.BaseStream); Pump(p.StandardError.BaseStream);
            return true;
        }
        private void Pump(Stream s) {
            Thread t = new Thread(() => {
                Decoder dec = Encoding.UTF8.GetDecoder(); byte[] b = new byte[4096]; char[] c = new char[8192];
                try { int n; while ((n = s.Read(b, 0, b.Length)) > 0) { int m = dec.GetChars(b, 0, n, c, 0); lock (lk) { buf.Append(c, 0, m); } } } catch { }
            });
            t.IsBackground = true; t.Start();
        }
        public string Take() { lock (lk) { if (buf.Length == 0) return ""; string s = buf.ToString(); buf.Clear(); return s; } }
        public void Send(string text) {
            try { byte[] bytes = new UTF8Encoding(false).GetBytes(text); Stream bs = p.StandardInput.BaseStream; bs.Write(bytes, 0, bytes.Length); bs.Flush(); } catch { }
        }
        public void CloseInput() { try { p.StandardInput.BaseStream.Close(); } catch { } }
        public bool Exited { get { try { return p == null || p.HasExited; } catch { return true; } } }
        public int ExitCode { get { try { return p.ExitCode; } catch { return -1; } } }
        public void Kill() { try { if (p != null && !p.HasExited) { p.Kill(); p.WaitForExit(2000); } } catch { } }
    }
}
'@
        return $true
    } catch { return $false }
}
$EvTones = @{ Text = "#E6E9EF"; Muted = "#9AA4B5"; Dim = "#5B6475"; Success = "#7DD3A8"; Warning = "#E8C07D"; Danger = "#F7768E"; Input = "#7AA2F7" }
function New-EvBrush([string]$hex) { return (New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex))) }
function New-EvRunState {
    return @{ Runner = $null; Clock = $null; Log = $null; Para = $null; Part = $null; File = ""; Type = ""; Dir = ""; Exe = $null; Args = ""
              Errors = (New-Object System.Collections.Generic.List[object]); ErrMap = @{}; ErrIdx = -1; Timer = $null }
}
function Set-EvRunState([string]$text, [string]$tone = "Muted") {
    $evRunState.Text = $text; $evRunState.Foreground = New-EvBrush $EvTones[$tone]
    $bg = @{ Success = "#12352A"; Danger = "#3A1D27"; Warning = "#332A1A" }[$tone]; if (-not $bg) { $bg = "#1E293B" }
    $evRunChip.Background = New-EvBrush $bg
}
function Clear-EvOut {
    $evRunOut.Document.Blocks.Clear()
    $para = New-Object System.Windows.Documents.Paragraph; $para.Margin = New-Object System.Windows.Thickness 0
    $evRunOut.Document.Blocks.Add($para); $evRunOut.Document.PageWidth = [double]::NaN
    $script:EvRun.Para = $para
}
# add program output / messages to the output pane (output may arrive in pieces, e.g. a prompt without a newline)
function Add-EvOut([string]$text, [string]$tone = "Text") {
    if (-not $text) { return }
    if (-not $script:EvRun.Para) { Clear-EvOut }
    $para = $script:EvRun.Para
    $text = $text.Replace("`r`n", "`n").Replace("`r", "`n").Replace("`t", "    ")
    $brush = New-EvBrush $EvTones[$tone]
    $parts = $text.Split([char]10)
    for ($i = 0; $i -lt $parts.Length; $i++) {
        if ($i -gt 0) { $para.Inlines.Add((New-Object System.Windows.Documents.LineBreak)) }
        if ($parts[$i]) { $r = New-Object System.Windows.Documents.Run $parts[$i]; $r.Foreground = $brush; $para.Inlines.Add($r) }
    }
    while ($para.Inlines.Count -gt 6000) { $para.Inlines.Remove($para.Inlines.FirstInline) }
    $evRunOut.ScrollToEnd()
}
function Show-EvRunPane([bool]$show) {
    # the students list gets narrower while the output pane is open, so code and output both have room
    if ($show) { $evLeftCol.Width = New-Object System.Windows.GridLength 400 } else { $evLeftCol.Width = New-Object System.Windows.GridLength 610 }
    if ($show) {
        $evRunGap.Width = New-Object System.Windows.GridLength 10
        if ($evRunCol.Width.Value -eq 0) { $evRunCol.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) }
        $evRunPane.Visibility = "Visible"
    } else {
        $evRunGap.Width = New-Object System.Windows.GridLength 0
        $evRunCol.Width = New-Object System.Windows.GridLength 0
        $evRunPane.Visibility = "Collapsed"
    }
}
# line numbers next to the code; lines with an error get a red "!"
function Update-EvGutter {
    $n = 1; if ($evAnswer.Text) { $n = ($evAnswer.Text -split "`n").Count }
    $w = ([string]$n).Length
    $evGutter.Inlines.Clear()
    $red = New-EvBrush "#DC2626"
    for ($i = 1; $i -le $n; $i++) {
        if ($i -gt 1) { $evGutter.Inlines.Add((New-Object System.Windows.Documents.LineBreak)) }
        if ($script:EvRun.ErrMap.ContainsKey($i)) {
            $r = New-Object System.Windows.Documents.Run ("! " + ([string]$i).PadLeft($w)); $r.Foreground = $red; $r.FontWeight = "Bold"
        } else { $r = New-Object System.Windows.Documents.Run ("  " + ([string]$i).PadLeft($w)) }
        $evGutter.Inlines.Add($r)
    }
}
function Set-EvErrors($list) {
    $script:EvRun.Errors = $list; $script:EvRun.ErrMap = @{}; $script:EvRun.ErrIdx = -1
    foreach ($e in $list) { if (-not $script:EvRun.ErrMap.ContainsKey($e.Line)) { $script:EvRun.ErrMap[$e.Line] = $e.Msg } }
    Update-EvGutter; Update-EvErrBar
}
# compiler messages -> @{ Line; Msg } for the answer file (gcc / g++ / javac)
function Get-EvCompileErrors([string]$text, [string]$file) {
    $list = New-Object System.Collections.Generic.List[object]
    $f = [regex]::Escape($file)
    foreach ($ln in ($text -split "`r?`n")) {
        $m = [regex]::Match($ln, '(?:^|[\\/])' + $f + ':(\d+):(?:\d+:)?\s*(?:fatal )?error:\s*(.*)$')
        if ($m.Success) { $list.Add(@{ Line = [int]$m.Groups[1].Value; Msg = $m.Groups[2].Value.Trim() }) }
    }
    return ,$list
}
# a crash with a line number (Python traceback, Java exception) -> @{ Line; Msg }
function Get-EvRuntimeErrors([string]$text, [string]$file, [string]$type) {
    $list = New-Object System.Collections.Generic.List[object]
    $f = [regex]::Escape($file)
    $lines = @($text -split "`r?`n" | Where-Object { $_.Trim() })
    if ($type -eq "python") {
        $ms = [regex]::Matches($text, 'File "(?:[^"]*[\\/])?' + $f + '", line (\d+)')
        if ($ms.Count) { $msg = ""; if ($lines.Count) { $msg = $lines[$lines.Count - 1].Trim() }; $list.Add(@{ Line = [int]$ms[$ms.Count - 1].Groups[1].Value; Msg = $msg }) }
    } elseif ($type -eq "java") {
        $m = [regex]::Match($text, '\(' + $f + ':(\d+)\)')
        if ($m.Success) { $msg = ($lines | Where-Object { $_ -match 'Exception|Error' } | Select-Object -First 1); $list.Add(@{ Line = [int]$m.Groups[1].Value; Msg = ([string]$msg).Trim() }) }
    }
    return ,$list
}
# the error of the line the cursor is on (or a summary) under the code
function Update-EvErrBar {
    $errs = $script:EvRun.Errors
    if (-not $errs -or $errs.Count -eq 0) { $evErrBar.Visibility = "Collapsed"; return }
    $line = 0; try { $line = $evAnswer.GetLineIndexFromCharacterIndex($evAnswer.CaretIndex) + 1 } catch { }
    if ($script:EvRun.ErrMap.ContainsKey($line)) { $evErrText.Text = ("Line " + $line + ":  " + $script:EvRun.ErrMap[$line]) }
    else { $evErrText.Text = ([string]$errs.Count + " error(s) - first on line " + $errs[0].Line + ". Lines with an error are marked with a red ! - click 'Next error'.") }
    $evNextErr.Visibility = "Visible"
    $evErrBar.Visibility = "Visible"
}
function Show-EvCodeLine([int]$line) {
    $lines = $evAnswer.Text -split "`n"
    if ($line -lt 1 -or $line -gt $lines.Count) { return }
    $start = 0; for ($i = 0; $i -lt $line - 1; $i++) { $start += $lines[$i].Length + 1 }
    [void]$evAnswer.Focus()
    $evAnswer.Select($start, $lines[$line - 1].TrimEnd("`r").Length)
    $evAnswer.ScrollToLine([Math]::Max(0, $line - 3))
    Update-EvErrBar
}
function Show-EvNextError {
    $errs = $script:EvRun.Errors; if (-not $errs -or $errs.Count -eq 0) { return }
    $script:EvRun.ErrIdx = ($script:EvRun.ErrIdx + 1) % $errs.Count
    Show-EvCodeLine $errs[$script:EvRun.ErrIdx].Line
}
function Set-EvRunning([bool]$on) {
    $evRunStop.IsEnabled = $on; $evRunEof.IsEnabled = $on; $evRunInput.IsEnabled = $on
    if ($on) { [void]$evRunInput.Focus() }
}
function Stop-EvRun([string]$why) {
    $R = $script:EvRun
    if (-not $R.Runner) { return }
    $R.Runner.Kill(); Start-Sleep -Milliseconds 80
    $t = $R.Runner.Take(); if ($t) { Add-EvOut $t }
    Add-EvOut ("`n--- " + $why + " ---`n") "Warning"
    $R.Runner = $null; Set-EvRunning $false; Set-EvRunState $why "Warning"
}
# leave run mode quietly (another student / part chosen, window closing)
function Reset-EvRun {
    if ($script:EvRun.Runner) { $script:EvRun.Runner.Kill(); $script:EvRun.Runner = $null }
    Set-EvRunning $false
    $script:EvRun.Errors = New-Object System.Collections.Generic.List[object]; $script:EvRun.ErrMap = @{}; $script:EvRun.ErrIdx = -1
    $evErrBar.Visibility = "Collapsed"
    Clear-EvOut; Set-EvRunState "ready" "Muted"
    if ($evRunPane.Visibility -eq "Visible") { Add-EvOut "Click 'Run code' (F5) to run this answer.`n" "Dim" }
}
# F5: compile the answer (copy), show errors on their lines, start the program in the output pane
function Start-EvRun {
    $si = $evStudents.SelectedIndex; $pi = $evParts.SelectedIndex
    if ($si -lt 0 -or $pi -lt 0) { return }
    $st = $script:EvList[$si]; $p = $st.Parts[$pi]
    if ($p.Type -eq "text") { Set-EvStatus "This is a theory answer - there is nothing to run."; return }
    if ($st.Problem -or -not $p.Path -or -not (Test-Path -LiteralPath $p.Path)) { Set-EvStatus "This submission has no answer file for this question - nothing to run."; return }
    if ($script:EvRun.Runner) { $script:EvRun.Runner.Kill(); $script:EvRun.Runner = $null }
    $R = $script:EvRun
    Show-EvRunPane $true
    Clear-EvOut; Set-EvErrors (New-Object System.Collections.Generic.List[object]); Set-EvRunning $false
    if ($p.Type -eq "sql") {
        # SQL: runs at once on the question's tables (nothing to type) - result tables, then any errors
        $q = $script:Exam.Questions[$p.Index]
        Add-EvOut ("--- " + $st.Enroll + "  -  " + $p.Label + "  (" + (Split-Path $p.Path -Leaf) + ") on the question's tables ---`n") "Dim"
        $exe = Find-Sqlite
        if (-not $exe) { Add-EvOut "To run this answer this PC needs SQLite (sqlite3.exe - lab-setup installs it).`n" "Warning"; Set-EvRunState "cannot run here" "Warning"; return }
        $sqlRes = Invoke-Sql $exe $q.Setup ([System.IO.File]::ReadAllText($p.Path)) "" $SqliteArgsShow
        if ($sqlRes.Out.Trim()) { Add-EvOut (($sqlRes.Out -replace "`r", "").TrimEnd() + "`n") "Text" } else { Add-EvOut "(no rows printed)`n" "Muted" }
        if ($sqlRes.Err.Trim()) {
            Add-EvOut "`n" "Text"
            foreach ($ln in ($sqlRes.Err.Trim() -split "`r?`n")) { $tone = "Muted"; if ($ln -match '(?i)error') { $tone = "Danger" }; Add-EvOut ($ln + "`n") $tone }
            Set-EvRunState "finished with SQL errors" "Danger"
        } elseif ($sqlRes.TimedOut) { Set-EvRunState "stopped after 20 s" "Warning" }
        else { Set-EvRunState "finished" "Success" }
        return
    }
    if ($p.Type -eq "oracle") {
        # Oracle: runs at once on the question's tables (nothing to type) - rows/DBMS_OUTPUT, then any ORA- errors
        $q = $script:Exam.Questions[$p.Index]
        Add-EvOut ("--- " + $st.Enroll + "  -  " + $p.Label + "  (" + (Split-Path $p.Path -Leaf) + ") on Oracle XE, the question's tables ---`n") "Dim"
        $exe = Find-Sqlplus
        if (-not $exe) { Add-EvOut "To run this answer this PC needs Oracle Database XE (sqlplus).`n" "Warning"; Set-EvRunState "cannot run here" "Warning"; return }
        $oRes = Invoke-Oracle $exe $q.Setup ([System.IO.File]::ReadAllText($p.Path)) "" $true
        if (-not $oRes.Connected) { Add-EvOut ("Oracle is not reachable on this PC (" + $oRes.ConnectMsg + "). Start Oracle, or mark by hand.`n") "Warning"; Set-EvRunState "Oracle not reachable" "Warning"; return }
        if ($oRes.Out.Trim()) { Add-EvOut (($oRes.Out -replace "`r", "").TrimEnd() + "`n") "Text" } else { Add-EvOut "(no rows printed)`n" "Muted" }
        if ($oRes.Err.Trim()) {
            Add-EvOut "`n" "Text"
            foreach ($ln in ($oRes.Err.Trim() -split "`r?`n")) { $tone = "Muted"; if ($ln -match '^(ORA|PLS|SP2)-') { $tone = "Danger" }; Add-EvOut ($ln + "`n") $tone }
            Set-EvRunState "finished with Oracle errors" "Danger"
        } elseif ($oRes.TimedOut) { Set-EvRunState "stopped after 40 s" "Warning" }
        else { Set-EvRunState "finished" "Success" }
        return
    }
    $file = Split-Path $p.Path -Leaf
    $dir = Join-Path $st.Dir ("_live_" + $p.Index)
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    Copy-Item -LiteralPath $p.Path -Destination (Join-Path $dir $file) -Force
    $R.File = $file; $R.Type = $p.Type; $R.Dir = $dir; $R.Exe = $null; $R.Args = ""
    $missing = ""; $cr = $null
    Set-EvRunState "compiling..." "Muted"
    Add-EvOut ("--- " + $st.Enroll + "  -  " + $p.Label + "  (" + $file + ") ---`n") "Dim"
    $script:EvWin.Dispatcher.Invoke([Action]{ }, [System.Windows.Threading.DispatcherPriority]::Background)
    $script:EvWin.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        switch ($p.Type) {
            "java" {
                $javac = Find-Tool @("javac"); $java = Find-Tool @("java")
                if (-not $javac -or -not $java) { $missing = "a Java JDK (javac)"; break }
                $cr = Invoke-Program $javac ('"' + $file + '"') $dir "" 60
                $cls = Get-JavaClass ([System.IO.File]::ReadAllText((Join-Path $dir $file)))
                if (-not $cls) { $cls = [System.IO.Path]::GetFileNameWithoutExtension($file) }
                $R.Exe = $java; $R.Args = ("-cp . " + $cls)
            }
            { $_ -eq "c" -or $_ -eq "cpp" } {
                if ($p.Type -eq "c") { $cc = Find-Tool @("gcc") } else { $cc = Find-Tool @("g++") }
                if (-not $cc) { $missing = "a C/C++ compiler (gcc / g++)"; break }
                # compiled together with the answer so that printf output appears at once (not only at the end)
                [System.IO.File]::WriteAllText((Join-Path $dir "zz_unbuffered.c"), "#include <stdio.h>`n static void __attribute__((constructor)) eval_unbuffered(void) { setvbuf(stdout, NULL, _IONBF, 0); setvbuf(stderr, NULL, _IONBF, 0); }`n", $Utf8NoBom)
                $cr = Invoke-Program $cc ('"' + $file + '" zz_unbuffered.c -o answer.exe') $dir "" 60
                $R.Exe = (Join-Path $dir "answer.exe"); $R.Args = ""
            }
            "python" {
                $py = Find-Tool @("py", "python", "python3")
                if (-not $py) { $missing = "Python"; break }
                $R.Exe = $py; $R.Args = ('-u "' + $file + '"')
            }
        }
    } finally { $script:EvWin.Cursor = $null }
    if ($missing) {
        Add-EvOut ("To run this answer this PC needs " + $missing + ".`n") "Warning"
        Set-EvRunState "cannot run here" "Warning"; return
    }
    if ($cr) {
        $out = ($cr.Out + $cr.Err).Trim()
        foreach ($ln in ($out -split "`r?`n")) {
            if (-not $ln) { continue }
            $tone = "Muted"; if ($ln -match '\berror\b') { $tone = "Danger" } elseif ($ln -match '\bwarning\b') { $tone = "Warning" }
            Add-EvOut ($ln + "`n") $tone
        }
        if ($cr.ExitCode -ne 0) {
            $errs = Get-EvCompileErrors $out $file
            Set-EvErrors $errs
            if ($errs.Count) { Set-EvRunState ([string]$errs.Count + " compile error(s)") "Danger"; $script:EvRun.ErrIdx = -1; Show-EvNextError }
            else { Set-EvRunState "does not compile" "Danger" }
            return
        }
    }
    if (-not (Initialize-EvRunner)) { Add-EvOut "Running here is not possible on this PC - use 'Run tests for this student'.`n" "Warning"; Set-EvRunState "cannot run here" "Warning"; return }
    $oldIn = $null; try { $oldIn = [Console]::InputEncoding; [Console]::InputEncoding = $Utf8NoBom } catch { }
    $run = New-Object ExamRun.Runner
    try {
        $ok = $run.Start($R.Exe, $R.Args, $dir)
        if (-not $ok) { Start-Sleep -Milliseconds 1500; $run = New-Object ExamRun.Runner; $ok = $run.Start($R.Exe, $R.Args, $dir) }
    } finally { if ($oldIn) { try { [Console]::InputEncoding = $oldIn } catch { } } }
    if (-not $ok) {
        Add-EvOut ("The program could not be started on this PC (" + $run.Error + ").`nThis is a Windows restriction, not a mistake in the answer.`n") "Warning"
        Set-EvRunState "could not start" "Warning"; return
    }
    Add-EvOut "--- running: type the program's input below and press Enter ---`n" "Dim"
    $R.Runner = $run; $R.Clock = [System.Diagnostics.Stopwatch]::StartNew(); $R.Log = New-Object System.Text.StringBuilder
    Set-EvRunState "running" "Success"; Set-EvRunning $true
    if (-not $R.Timer) {
        $R.Timer = New-Object System.Windows.Threading.DispatcherTimer
        $R.Timer.Interval = [TimeSpan]::FromMilliseconds(60)
        $R.Timer.Add_Tick({ try { Update-EvRun } catch { } })
    }
    $R.Timer.Start()
}
# timer: new output, program finished, time limit
function Update-EvRun {
    $R = $script:EvRun
    if (-not $R.Runner) { if ($R.Timer) { $R.Timer.Stop() }; return }
    $t = $R.Runner.Take(); if ($t) { Add-EvOut $t; [void]$R.Log.Append($t) }
    if ($R.Runner.Exited) {
        Start-Sleep -Milliseconds 80
        $t = $R.Runner.Take(); if ($t) { Add-EvOut $t; [void]$R.Log.Append($t) }
        $code = $R.Runner.ExitCode; $secs = [Math]::Round($R.Clock.Elapsed.TotalSeconds, 1)
        $R.Runner = $null; $R.Timer.Stop(); Set-EvRunning $false
        if ($code -eq 0) { Add-EvOut ("`n--- finished in " + $secs + " s ---`n") "Success"; Set-EvRunState "finished" "Success" }
        else {
            Add-EvOut ("`n--- ended with exit code " + $code + " (runtime error?) ---`n") "Warning"
            $errs = Get-EvRuntimeErrors $R.Log.ToString() $R.File $R.Type
            Set-EvErrors $errs
            if ($errs.Count) { Set-EvRunState ("runtime error on line " + $errs[0].Line) "Danger"; $R.ErrIdx = -1; Show-EvNextError } else { Set-EvRunState "runtime error" "Warning" }
        }
        return
    }
    if ($R.Clock.Elapsed.TotalSeconds -ge $EvRunLimitSec) { Stop-EvRun ("stopped after " + ($EvRunLimitSec / 60) + " minutes") }
}
function Send-EvInput {
    $R = $script:EvRun; if (-not $R.Runner) { return }
    $t = $evRunInput.Text; $evRunInput.Text = ""
    Add-EvOut ($t + "`n") "Input"
    $R.Runner.Send($t + "`n")
}

# The exam a sealed submission belongs to: its readable outside label (SubjectCode, ExamTitle). The answers stay sealed.
function Get-SealedHeader([string]$path) {
    $br = $null
    try {
        $br = New-Object System.IO.BinaryReader([System.IO.File]::OpenRead($path))
        if ([System.Text.Encoding]::ASCII.GetString($br.ReadBytes(8)) -ne "EXAMSUB1") { return $null }
        $n = $br.ReadInt32(); if ($n -le 0 -or $n -gt 100000) { return $null }
        return ([System.Text.Encoding]::UTF8.GetString($br.ReadBytes($n)) | ConvertFrom-Json)
    } catch { return $null } finally { if ($br) { $br.Close() } }
}
# The exam file (with its key) that submissions belong to: searched in the submissions' folder, the two folders
# above it (and their sub-folders, e.g. <exam>_FacultyTools) and the folder of the exam that is open now.
# The main exam file (saved after generating) is preferred over the _FacultyTools copy, then the newest.
function Find-ExamFileFor($hdr, [string]$folder) {
    if (-not $hdr) { return $null }
    $dirs = New-Object System.Collections.Generic.List[string]
    $d = $folder; for ($i = 0; $i -lt 3 -and $d; $i++) { $dirs.Add($d); $d = Split-Path $d -Parent }
    if ($script:ProjectPath) { $dirs.Add((Split-Path $script:ProjectPath -Parent)) }
    $best = $null; $bestKey = ""
    foreach ($dd in @($dirs | Select-Object -Unique)) {
        foreach ($fi in @(Get-ChildItem -LiteralPath $dd -Filter *.exam.json -Recurse -Depth 2 -File -ErrorAction SilentlyContinue | Select-Object -First 80)) {
            $o = $null; try { $o = [System.IO.File]::ReadAllText($fi.FullName) | ConvertFrom-Json } catch { }
            if (-not $o -or -not $o.SubmissionKey -or -not $o.SubmissionKey.PrivateProtected) { continue }
            if ([string]$o.SubjectCode -ne [string]$hdr.SubjectCode -or [string]$o.Title -ne [string]$hdr.ExamTitle) { continue }
            $rank = @("0", "1")[[int][bool]$o.LastGenerated] + $fi.LastWriteTime.ToString("yyyyMMddHHmmss")
            if ($rank -gt $bestKey) { $bestKey = $rank; $best = $fi.FullName }
        }
    }
    return $best
}
# Submissions of ANOTHER exam (or the open exam has no key): open the right exam file - found automatically,
# or chosen by the faculty. Returns $true when the right exam is now open.
function Switch-ToExamOf($hdr, [string]$path) {
    $what = "another exam"; if ($hdr) { $what = "'" + [string]$hdr.ExamTitle + "' (" + [string]$hdr.SubjectCode + ")" }
    $openName = "a new, unsaved exam"; if ($script:ProjectPath) { $openName = "'" + $script:Exam.Title + "'" }
    if (-not $script:Exam.KeyPrivate) { $openName += ", which has no key" }
    $cand = Find-ExamFileFor $hdr $path
    if ($cand) {
        # Fresh launch / nothing to lose (no saved exam open, no unsaved edits, no key): just open the
        # right exam for these submissions - no prompt. Only ask when a real exam is open in the app.
        $throwaway = (-not $script:ProjectPath) -and (-not $script:Dirty) -and (-not $script:Exam.KeyPrivate)
        if (-not $throwaway) {
            $r = Show-Msg ("These submissions belong to " + $what + ", but the exam open in the app is " + $openName + ".`r`n`r`nThe right exam file was found:`r`n  " + $cand + "`r`n`r`nOpen it now?") "Question" "YesNo"
            if ($r -ne "Yes") { return $false }
        }
    } else {
        $r = Show-Msg ("These submissions belong to " + $what + ", but the exam open in the app is " + $openName + ", so it cannot open them.`r`n`r`nClick OK and choose the exam file the room was generated from (saved where you generated the room, or <exam>_FacultyTools\<exam>.exam.json).") "Warning" "OKCancel"
        if ($r -ne "OK") { return $false }
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = "Choose the exam file of these submissions"; $dlg.Filter = "Exam files (*.exam.json)|*.exam.json"; $dlg.InitialDirectory = $path
        if ($dlg.ShowDialog($script:EvWin) -ne $true) { return $false }
        $cand = $dlg.FileName
    }
    if (-not (Confirm-Discard)) { return $false }
    $ex = Import-Project $cand
    if (-not $ex.KeyPrivate) { [void](Show-Msg ("This exam file has no key either:`r`n  " + $cand + "`r`n`r`nUse the exam file saved after the room was generated, or the one in the <exam>_FacultyTools folder.") "Warning"); return $false }
    $script:Exam = $ex
    if ($script:Exam.Questions.Count -eq 0) { [void]$script:Exam.Questions.Add((New-Question $true)) }
    $script:ProjectPath = $cand; Show-Exam; Set-Status ("Opened: " + $cand)
    $script:EvRsa = $null; $evTitle.Text = "Evaluate  -  " + $script:Exam.Title
    return $true
}

function Open-EvFolder([string]$path) {
    $rsa = $null
    $found = Find-SubmissionFiles $path
    $nSealed = @($found | Where-Object { $_.Extension -eq ".examsub" }).Count
    if ($nSealed -gt 0) {
        # the submissions' outside label says which exam they belong to: if that is not the open exam (or the open
        # exam has no key), open the right exam file first
        $hdr = Get-SealedHeader (@($found | Where-Object { $_.Extension -eq ".examsub" })[0]).FullName
        $same = $hdr -and [string]$hdr.SubjectCode -eq [string]$script:Exam.SubjectCode -and [string]$hdr.ExamTitle -eq [string]$script:Exam.Title
        if (-not $script:Exam.KeyPrivate -or ($hdr -and -not $same)) {
            if (-not (Switch-ToExamOf $hdr $path)) { Set-EvStatus "These submissions belong to another exam - open its exam file (from where you generated the room, or <exam>_FacultyTools)."; return }
        }
        $rsa = Get-EvKey
        if (-not $rsa) {
            Set-EvStatus ("Found " + $nSealed + " sealed submission(s) - they open only with the faculty password. Choose them again and type the password.")
            [void](Show-Msg ("Found " + $nSealed + " sealed submission(s) in:`r`n  " + $path + "`r`n`r`nThey can be opened only with the faculty password of this exam. Choose them again and type the password.") "Information")
            return
        }
    }
    $script:EvWin.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        Set-EvStatus "Opening submissions..."
        $script:EvFolder = $path
        $script:EvList = Load-Submissions $path $rsa
        $evStudents.ItemsSource = (Get-EvRows)
        $diff = @($script:EvList | Where-Object { $_.ExamCheck -eq "DIFFERENT" -or $_.ExamCheck -eq "NOT SEALED" }).Count
        $bad = @($script:EvList | Where-Object { $_.Problem }).Count
        $dup = @($script:EvList | Where-Object { $_.Duplicate }).Count
        $msg = [string]$script:EvList.Count + " submission(s) loaded from " + $path
        if ($script:EvList.Count -eq 0) { $msg = "No submissions (*.examsub or *_submission.zip) in " + $path }
        if ($diff) { $msg += "   -   WARNING: $diff with CHANGED or different exam files (see each student)" }
        if ($bad) { $msg += "   -   $bad could NOT be opened (see ERROR in the list)" }
        if ($dup) { $msg += "   -   $dup file(s) share an enrollment number (see DUPLICATE)" }
        $open = Find-UnsubmittedRooms $path
        if ($open.Count) { $msg += "   -   $($open.Count) student room(s) NOT submitted yet" }
        Set-EvStatus $msg
        if ($script:EvList.Count -gt 0) { $evStudents.SelectedIndex = 0 }
    } finally { $script:EvWin.Cursor = $null }
    if ($script:EvList.Count -eq 0) {
        # nothing found: say exactly where we looked and what to do
        $t = "No submissions were found in:`r`n  " + $path + "`r`n(including all its sub-folders)`r`n`r`n"
        if ($open.Count) {
            $t += "These student exam rooms are there but were NOT submitted yet - they contain no sealed file:`r`n"
            $t += (($open | Select-Object -First 8 | ForEach-Object { "  - " + $_ }) -join "`r`n")
            if ($open.Count -gt 8) { $t += "`r`n  ... and " + ($open.Count - 8) + " more" }
            $t += "`r`n`r`nThe student must finish with S (Final submit) and type SUBMIT, or the faculty can collect it on that PC: F (or X on the lock screen), faculty password, REMOVE. That creates the sealed <enrollment>_<code>.examsub file.`r`n`r`n"
        }
        $t += "What to collect: each student's  <enrollment>_<code>.examsub  file (it is left in the student's exam-room folder after the final submission). Put them - or the whole student-room folders - into one folder and choose that folder here."
        [void](Show-Msg $t "Information")
    }
}

function Show-EvaluateWindow([string]$StartFolder) {
    Save-CurrentQuestion; Read-ExamDetails
    if ($script:Exam.Questions.Count -eq 0) { [void](Show-Msg "Open (or create) the exam first - the evaluation uses its questions, marks and test cases." "Warning"); return }
    $ew = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $EvalXaml))
    if ($window -and $window.IsVisible) { $ew.Owner = $window; if ($window.Icon) { $ew.Icon = $window.Icon } }
    $script:EvStart = $StartFolder
    $ew.Add_ContentRendered({ if ($script:EvStart -and (Test-Path -LiteralPath $script:EvStart)) { $f = $script:EvStart; $script:EvStart = $null; Invoke-Safe { Open-EvFolder $f } } })
    $script:EvWin = $ew
    foreach ($n in @("evTitle","evChoose","evChooseFolder","evRunAll","evSave","evCsv","evStatus","evStudents","evStudentBox","evInfo","evRunOne","evParts",
                     "evAnswerLbl","evAnswer","evTests","evMarks","evMax","evUseSuggested","evRemark",
                     "evRunCode","evRunGap","evRunCol","evGutterScroll","evGutter","evErrBar","evNextErr","evErrText","evRunPane","evRunChip",
                     "evLeftCol","evRunState","evRunHide","evRunStop","evRunAgain","evRunEof","evRunInput","evRunOut")) {
        Set-Variable -Name $n -Value $ew.FindName($n) -Scope Script
    }
    $script:EvRun = New-EvRunState
    Clear-EvOut
    # run an answer next to its code
    $evAnswer.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler]{ param($s, $e) $evGutterScroll.ScrollToVerticalOffset($e.VerticalOffset) })
    $evAnswer.Add_SelectionChanged({ if ($script:EvRun.Errors.Count) { Update-EvErrBar } })
    $evRunCode.Add_Click({ Invoke-Safe { Start-EvRun } })
    $evRunAgain.Add_Click({ Invoke-Safe { Start-EvRun } })
    $evRunStop.Add_Click({ Invoke-Safe { Stop-EvRun "stopped" } })
    $evRunHide.Add_Click({ Invoke-Safe { if ($script:EvRun.Runner) { Stop-EvRun "stopped" }; Show-EvRunPane $false } })
    $evRunEof.Add_Click({ if ($script:EvRun.Runner) { $script:EvRun.Runner.CloseInput(); Add-EvOut "(end of input)`n" "Dim"; [void]$evRunInput.Focus() } })
    $evNextErr.Add_Click({ Invoke-Safe { Show-EvNextError } })
    $evRunInput.Add_PreviewKeyDown({ param($s, $e)
        if ($e.Key -eq "Return") { Send-EvInput; $e.Handled = $true }
        elseif ($e.Key -eq "Z" -and [System.Windows.Input.Keyboard]::Modifiers -eq "Control") { if ($script:EvRun.Runner) { $script:EvRun.Runner.CloseInput(); Add-EvOut "(end of input)`n" "Dim" }; $e.Handled = $true }
        elseif ($e.Key -eq "C" -and [System.Windows.Input.Keyboard]::Modifiers -eq "Control" -and $evRunInput.SelectionLength -eq 0) { Stop-EvRun "stopped with Ctrl+C"; $e.Handled = $true }
    })
    $ew.Add_PreviewKeyDown({ param($s, $e)
        if (-not $evStudentBox.IsEnabled) { return }
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -eq "Control")
        if ($e.Key -eq "F5") { Invoke-Safe { Start-EvRun }; $e.Handled = $true }
        elseif ($e.Key -eq "F4") { if ($script:EvRun.Runner) { Stop-EvRun "stopped" }; Show-EvRunPane ($evRunPane.Visibility -ne "Visible"); $e.Handled = $true }
        elseif ($ctrl -and $e.Key -eq "E") { Show-EvNextError; $e.Handled = $true }
    })
    $evTitle.Text = "Evaluate  -  " + $script:Exam.Title
    $script:EvList = New-Object System.Collections.ArrayList
    $script:EvFolder = $null; $script:EvLoading = $false; $script:EvDirty = $false; $script:EvRsa = $null

    # pick a FILE (the student's .examsub is visible here - a folder picker shows no files): its whole
    # folder, sub-folders included, is opened
    $evChoose.Add_Click({ Invoke-Safe {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = "Choose a student's sealed submission (.examsub) - all submissions in that folder are opened"
        $dlg.Filter = "Sealed submissions (*.examsub)|*.examsub|Older submissions (*_submission.zip)|*_submission.zip|All files (*.*)|*.*"
        $dlg.Multiselect = $true
        if ($script:EvFolder -and (Test-Path -LiteralPath $script:EvFolder)) { $dlg.InitialDirectory = $script:EvFolder }
        elseif ($script:ProjectPath) { $dlg.InitialDirectory = Split-Path $script:ProjectPath -Parent }
        if ($dlg.ShowDialog($script:EvWin) -ne $true) { return }
        Open-EvFolder (Split-Path $dlg.FileNames[0] -Parent)
    } })
    $evChooseFolder.Add_Click({ Invoke-Safe {
        $start = $null
        if ($script:EvFolder) { $start = $script:EvFolder } elseif ($script:ProjectPath) { $start = Split-Path $script:ProjectPath -Parent }
        $f = Select-Folder "Choose the folder with the students' sealed .examsub files (or their exam-room folders)" $start $script:EvWin
        if (-not $f) { return }
        Open-EvFolder $f
    } })
    # a folder (or a sealed file) can also be dragged onto the Evaluate window
    $ew.AllowDrop = $true
    $ew.Add_Drop({ param($s, $e) Invoke-Safe {
        if (-not $e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) { return }
        $p = @($e.Data.GetData([System.Windows.DataFormats]::FileDrop))[0]
        if (-not $p) { return }
        if (Test-Path -LiteralPath $p -PathType Leaf) { $p = Split-Path $p -Parent }
        Open-EvFolder $p
    } })
    $evStudents.Add_SelectionChanged({ if ($script:EvLoading) { return }; Invoke-Safe { Show-EvStudent } })
    $evParts.Add_SelectionChanged({ if ($script:EvLoading) { return }; Invoke-Safe { Show-EvPart } })
    $evRunOne.Add_Click({ Invoke-Safe {
        $i = $evStudents.SelectedIndex; if ($i -lt 0) { return }
        $script:EvWin.Cursor = [System.Windows.Input.Cursors]::Wait
        try { Set-EvStatus ("Running tests for " + $script:EvList[$i].Enroll + "..."); Run-StudentTests $script:EvList[$i]; $script:EvDirty = $true }
        finally { $script:EvWin.Cursor = $null }
        Refresh-EvStudents; Show-EvStudent; Set-EvStatus "Tests finished. Check the suggested marks, change them if needed, then click 'Save marks'."
    } })
    $evRunAll.Add_Click({ Invoke-Safe {
        if ($script:EvList.Count -eq 0) { return }
        $script:EvWin.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            for ($k = 0; $k -lt $script:EvList.Count; $k++) {
                Set-EvStatus ("Running tests: student " + ($k + 1) + " of " + $script:EvList.Count + " (" + $script:EvList[$k].Enroll + ")...")
                Run-StudentTests $script:EvList[$k]
            }
            $script:EvDirty = $true
        } finally { $script:EvWin.Cursor = $null }
        Refresh-EvStudents; Show-EvStudent
        Set-EvStatus "Tests finished for all students. Theory answers still need your marks. Then click 'Save marks'."
    } })
    $evMarks.Add_TextChanged({
        if ($script:EvLoading) { return }
        $si = $evStudents.SelectedIndex; $pi = $evParts.SelectedIndex; if ($si -lt 0 -or $pi -lt 0) { return }
        $p = $script:EvList[$si].Parts[$pi]; $v = 0; $t = $evMarks.Text.Trim()
        if ($t -eq "") { $p.Marks = "" }
        elseif ([int]::TryParse($t, [ref]$v) -and $v -ge 0 -and $v -le $p.Max) { $p.Marks = [string]$v; $evMarks.Background = [System.Windows.Media.Brushes]::White }
        else { $evMarks.Background = [System.Windows.Media.Brushes]::MistyRose; return }
        $script:EvDirty = $true
        $evParts.Items[$pi].Content = Format-EvPart $p
        Refresh-EvStudents
    })
    $evRemark.Add_TextChanged({
        if ($script:EvLoading) { return }
        $si = $evStudents.SelectedIndex; $pi = $evParts.SelectedIndex; if ($si -lt 0 -or $pi -lt 0) { return }
        $script:EvList[$si].Parts[$pi].Remark = $evRemark.Text; $script:EvDirty = $true
    })
    $evUseSuggested.Add_Click({ $si = $evStudents.SelectedIndex; $pi = $evParts.SelectedIndex; if ($si -ge 0 -and $pi -ge 0) { $evMarks.Text = $script:EvList[$si].Parts[$pi].Suggested } })
    $evSave.Add_Click({ Invoke-Safe {
        if (-not $script:EvFolder -or $script:EvList.Count -eq 0) { return }
        $n = Save-AllMarks $script:EvList $script:EvFolder
        $script:EvDirty = $false
        $left = @($script:EvList | Where-Object { -not (Get-StudentTotal $_).Done }).Count
        $msg = "Marks saved. Class marks sheet updated: " + (Split-Path (Get-ClassSheetPath $script:EvFolder) -Leaf) + " (all students).  $n evaluation sheet(s) in 'evaluations'."
        if ($script:ClassSheetError) { $msg = "Marks saved, BUT: " + $script:ClassSheetError }
        if ($left) { $msg += "  $left student(s) are not fully marked yet (marked with * in the list)." }
        Set-EvStatus $msg
    } })
    $evCsv.Add_Click({ Invoke-Safe {
        if ($script:EvList.Count -eq 0) { return }
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Filter = "Marks sheet (*.csv)|*.csv"; $dlg.InitialDirectory = $script:EvFolder
        $dlg.FileName = ((($script:Exam.SubjectCode + " " + $script:Exam.Title) -replace '[^A-Za-z0-9]+', '_').Trim('_')) + "_marks.csv"
        if ($dlg.ShowDialog($script:EvWin) -ne $true) { return }
        Export-MarksSheet $script:EvList $dlg.FileName
        Set-EvStatus ("Marks sheet saved: " + $dlg.FileName)
        if ((Show-Msg ("Marks sheet saved:`r`n" + $dlg.FileName + "`r`n`r`nOpen it now?") "Information" "YesNo") -eq "Yes") { Start-Process -FilePath $dlg.FileName }
    } })
    $ew.Add_Closing({ param($s, $e)
        if ($script:EvDirty -and $script:EvFolder) {
            $r = Show-Msg "Save the marks before closing?" "Question" "YesNoCancel"
            if ($r -eq "Cancel") { $e.Cancel = $true; return }
            if ($r -eq "Yes") { try { [void](Save-AllMarks $script:EvList $script:EvFolder) } catch { } }
        }
        if ($script:EvRun) { if ($script:EvRun.Runner) { $script:EvRun.Runner.Kill(); $script:EvRun.Runner = $null }; if ($script:EvRun.Timer) { $script:EvRun.Timer.Stop() } }
    })
    [void]$ew.ShowDialog()
    if ($script:EvalTemp -and (Test-Path -LiteralPath $script:EvalTemp)) { Remove-Item -LiteralPath $script:EvalTemp -Recurse -Force -ErrorAction SilentlyContinue }
    $script:EvalTemp = $null
}

# ---------------- events ----------------
function Invoke-Safe([scriptblock]$action) {
    try { & $action }
    catch { [void](Show-Msg ("Something went wrong:`r`n`r`n" + $_.Exception.Message) "Error") }
}

$btnNew.Add_Click({ Invoke-Safe {
    if (-not (Confirm-Discard)) { return }
    $script:Exam = New-ExamModel; [void]$script:Exam.Questions.Add((New-Question $true))
    $script:ProjectPath = $null; Show-Exam; Set-Status "New exam."
} })
$btnOpen.Add_Click({ Invoke-Safe {
    if (-not (Confirm-Discard)) { return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "Exam files (*.exam.json)|*.exam.json|All files (*.*)|*.*"
    if ($script:ProjectPath) { $dlg.InitialDirectory = Split-Path $script:ProjectPath -Parent }
    if ($dlg.ShowDialog($window) -ne $true) { return }
    $script:Exam = Import-Project $dlg.FileName
    if ($script:Exam.Questions.Count -eq 0) { [void]$script:Exam.Questions.Add((New-Question $true)) }
    $script:ProjectPath = $dlg.FileName; Show-Exam; Set-Status ("Opened: " + $dlg.FileName)
} })
$btnSave.Add_Click({ Invoke-Safe { [void](Save-Project $false) } })
$btnSaveAs.Add_Click({ Invoke-Safe { [void](Save-Project $true) } })
$btnGenerate.Add_Click({ Invoke-Safe { Generate-Room } })
$btnPaper.Add_Click({ Invoke-Safe { Generate-Paper } })
$btnEvaluate.Add_Click({ Invoke-Safe { Show-EvaluateWindow } })

function Add-Question([bool]$newMain) {
    Save-CurrentQuestion
    $q = New-Question $newMain
    if (-not $newMain -and $script:CurIndex -ge 0) {
        # a new sub-part copies the answer type / CO of the part it follows
        $prev = $script:Exam.Questions[$script:CurIndex]; $q.Type = $prev.Type; $q.CO = $prev.CO
    }
    if ($q.Type -eq "java") { $q.Starter = Get-DefaultStarter "java" (Get-FreeJavaClass) } else { $q.Starter = Get-DefaultStarter $q.Type "" }
    # insert after the current question (and, for a new main question, after the rest of the current main question)
    $at = $script:Exam.Questions.Count
    if ($script:CurIndex -ge 0) {
        $at = $script:CurIndex + 1
        if ($newMain) { while ($at -lt $script:Exam.Questions.Count -and -not $script:Exam.Questions[$at].NewMain) { $at++ } }
    }
    $script:Exam.Questions.Insert($at, $q)
    $script:CurIndex = -1; Refresh-List $at
    Mark-Dirty; $txtQText.Focus() | Out-Null
}
$btnAddMain.Add_Click({ Invoke-Safe { Add-Question $true } })
$btnAddSub.Add_Click({ Invoke-Safe { Add-Question $false } })
$btnRemoveQ.Add_Click({ Invoke-Safe {
    $i = $script:CurIndex; if ($i -lt 0) { return }
    $labels = Get-QLabels
    if ((Show-Msg ("Remove " + $labels[$i] + ": " + (Get-QShortTitle $script:Exam.Questions[$i] 60) + " ?") "Question" "YesNo") -ne "Yes") { return }
    $wasMain = $script:Exam.Questions[$i].NewMain
    $script:Exam.Questions.RemoveAt($i)
    # if a main question's first part was removed, its next part becomes the start of that main question
    if ($wasMain -and $i -lt $script:Exam.Questions.Count) { $script:Exam.Questions[$i].NewMain = $true }
    $script:CurIndex = -1; Refresh-List ([Math]::Min($i, $script:Exam.Questions.Count - 1)); Mark-Dirty
} })
$btnUpQ.Add_Click({ Invoke-Safe {
    $i = $script:CurIndex; if ($i -le 0) { return }
    Save-CurrentQuestion
    $q = $script:Exam.Questions[$i]; $script:Exam.Questions.RemoveAt($i); $script:Exam.Questions.Insert($i - 1, $q)
    $script:CurIndex = -1; Refresh-List ($i - 1); Mark-Dirty
} })
$btnDownQ.Add_Click({ Invoke-Safe {
    $i = $script:CurIndex; if ($i -lt 0 -or $i -ge $script:Exam.Questions.Count - 1) { return }
    Save-CurrentQuestion
    $q = $script:Exam.Questions[$i]; $script:Exam.Questions.RemoveAt($i); $script:Exam.Questions.Insert($i + 1, $q)
    $script:CurIndex = -1; Refresh-List ($i + 1); Mark-Dirty
} })
$lstQuestions.Add_SelectionChanged({ Invoke-Safe {
    if ($script:Loading) { return }
    Save-CurrentQuestion
    $script:CurIndex = $lstQuestions.SelectedIndex
    Load-Question $script:CurIndex
} })

# live updates of the current question
foreach ($tb in @($txtQTitle, $txtMarks, $txtQText)) { $tb.Add_TextChanged({ if ($script:Loading) { return }; Save-CurrentQuestion; Refresh-AllItems; Mark-Dirty }) }
$txtStarter.Add_TextChanged({ if ($script:Loading) { return }; Mark-Dirty })
$txtSetup.Add_TextChanged({ if ($script:Loading) { return }; Mark-Dirty })
$txtAnswer.Add_TextChanged({ if ($script:Loading) { return }; Mark-Dirty })
$chkNewMain.Add_Click({ Invoke-Safe { if ($script:Loading) { return }; Save-CurrentQuestion; Refresh-AllItems; Mark-Dirty } })
$cmbBloom.Add_SelectionChanged({ if ($script:Loading) { return }; Mark-Dirty })
$cmbCO.Add_SelectionChanged({ if ($script:Loading) { return }; Mark-Dirty })
$cmbCO.Add_LostFocus({ if ($script:Loading) { return }; Mark-Dirty })
$cmbType.Add_SelectionChanged({ Invoke-Safe {
    if ($script:Loading -or $script:CurIndex -lt 0) { return }
    $q = $script:Exam.Questions[$script:CurIndex]
    $old = $q.Type; $oldStarter = $txtStarter.Text
    Save-CurrentQuestion
    $new = $q.Type
    if ($old -ne $new) {
        # replace the starter code only if it is empty or still the untouched default of the old type
        $oldDefault = Get-DefaultStarter $old (Get-JavaClass $oldStarter)
        if (-not $oldStarter.Trim() -or $oldStarter.Trim() -eq $oldDefault.Trim()) {
            $cls = Get-JavaClass $oldStarter; if (-not $cls) { $cls = Get-FreeJavaClass }
            $txtStarter.Text = Get-DefaultStarter $new $cls
            $q.Starter = $txtStarter.Text
        }
        Update-TypeDependent $new
        Refresh-AllItems; Mark-Dirty
    }
} })
$btnDefaultStarter.Add_Click({ Invoke-Safe {
    if ($script:CurIndex -lt 0) { return }
    Save-CurrentQuestion
    $q = $script:Exam.Questions[$script:CurIndex]
    if ($q.Starter.Trim() -and (Show-Msg "Replace the current starter code with the default one?" "Question" "YesNo") -ne "Yes") { return }
    $cls = Get-JavaClass $q.Starter; if (-not $cls) { $cls = Get-FreeJavaClass }
    $txtStarter.Text = Get-DefaultStarter $q.Type $cls
} })
$btnAddImage.Add_Click({ Invoke-Safe {
    if ($script:CurIndex -lt 0) { return }
    $q = $script:Exam.Questions[$script:CurIndex]
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = "Choose a picture for this question"
    $dlg.Filter = "Pictures (*.png; *.jpg; *.jpeg)|*.png;*.jpg;*.jpeg"
    if (-not $dlg.ShowDialog($window)) { return }
    $fi = New-Object System.IO.FileInfo($dlg.FileName)
    if ($fi.Length -gt $MaxImageBytes) {
        [void](Show-Msg ("This picture is " + [Math]::Round($fi.Length / 1MB, 1) + " MB. Please use a picture of at most 4 MB (for example save it as JPG, or make it smaller).") "Warning"); return
    }
    $b = [System.IO.File]::ReadAllBytes($dlg.FileName)
    if (-not (Get-ImageKind $b)) { [void](Show-Msg "Only PNG and JPG pictures can be used. Please save the picture as PNG or JPG and try again." "Warning"); return }
    try { [void](New-BitmapFromBytes $b) } catch { [void](Show-Msg ("This picture could not be opened: " + $_.Exception.Message) "Warning"); return }
    if ($q.Image -and (Show-Msg "Replace the picture of this question?" "Question" "YesNo") -ne "Yes") { return }
    $q.Image = [Convert]::ToBase64String($b); $q.ImageName = $fi.Name
    Update-ImageInfo $q; Refresh-AllItems; Mark-Dirty
    Set-Status ("Picture added to " + (Get-QLabels)[$script:CurIndex] + ". Students open it with I; it is also printed on the question paper.")
} })
$btnRemoveImage.Add_Click({ Invoke-Safe {
    if ($script:CurIndex -lt 0) { return }
    $q = $script:Exam.Questions[$script:CurIndex]
    if (-not $q.Image) { return }
    if ((Show-Msg "Remove the picture from this question?" "Question" "YesNo") -ne "Yes") { return }
    $q.Image = ""; $q.ImageName = ""
    Update-ImageInfo $q; Refresh-AllItems; Mark-Dirty
} })
$dgTests.Add_CellEditEnding({ Mark-Dirty })
$dgTests.Add_RowEditEnding({ Mark-Dirty })
$dgTests.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq "Delete" -and -not $dgTests.IsReadOnly) { Mark-Dirty } })

# exam details
foreach ($tb in @($txtTitle, $txtSubject, $txtInstitution, $txtUniversity, $txtInstitute, $txtExamName, $txtSubjectName,
                  $txtDate, $txtSemester, $txtSet, $txtTime, $txtInstructions, $wb0, $wb1, $wb2, $wb3, $wb4, $wb5)) { $tb.Add_TextChanged({ Mark-Dirty }) }
# date: type it, or pick it from the calendar (written as dd-mm-yyyy, the format of the GMIU paper)
$script:DateFormats = [string[]]@("dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "dd.MM.yyyy", "d.M.yyyy", "yyyy-MM-dd")
$script:DatePicking = $false
$btnDate.Add_Click({
    $d = [datetime]::MinValue
    $script:DatePicking = $true
    try {
        if ([datetime]::TryParseExact($txtDate.Text.Trim(), $script:DateFormats, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) {
            $calDate.SelectedDate = $d; $calDate.DisplayDate = $d
        } else { $calDate.SelectedDate = $null; $calDate.DisplayDate = [datetime]::Today }
    } finally { $script:DatePicking = $false }
    $popDate.IsOpen = $true
    [void]$calDate.Focus()
})
function Set-PaperDate([datetime]$d) {
    $txtDate.Text = $d.ToString("dd-MM-yyyy", [Globalization.CultureInfo]::InvariantCulture)
    $popDate.IsOpen = $false
    [void][System.Windows.Input.Mouse]::Capture($null)      # the calendar keeps the mouse after a click otherwise
}
# a click on a day (or Enter) takes the date; arrow keys only move around the calendar
$calDate.Add_PreviewMouseLeftButtonUp({ param($s, $e)
    $o = $e.OriginalSource
    while ($o -and -not ($o -is [System.Windows.Controls.Primitives.CalendarDayButton])) {
        if ($o -is [System.Windows.Media.Visual] -or $o -is [System.Windows.Media.Media3D.Visual3D]) { $o = [System.Windows.Media.VisualTreeHelper]::GetParent($o) } else { $o = $null }
    }
    if (-not $o) { return }
    $calDate.Dispatcher.BeginInvoke([Action]{ if ($calDate.SelectedDate) { Set-PaperDate $calDate.SelectedDate } }, [System.Windows.Threading.DispatcherPriority]::Input) | Out-Null
})
$calDate.Add_PreviewKeyDown({ param($s, $e)
    if ($e.Key -eq "Return" -and $calDate.SelectedDate) { Set-PaperDate $calDate.SelectedDate; $e.Handled = $true }
    elseif ($e.Key -eq "Escape") { $popDate.IsOpen = $false; $e.Handled = $true }
})
$btnDateToday.Add_Click({ Set-PaperDate ([datetime]::Today) })
# time: type it, or pick start + end (or start + duration) on the clock - written as "10:30 AM to 1:00 PM"
foreach ($cb in @($tmFromH, $tmToH)) { foreach ($h in 1..12) { [void]$cb.Items.Add([string]$h) } }
foreach ($cb in @($tmFromM, $tmToM)) { for ($m = 0; $m -lt 60; $m += 5) { [void]$cb.Items.Add($m.ToString("00")) } }
foreach ($cb in @($tmFromAP, $tmToAP)) { [void]$cb.Items.Add("AM"); [void]$cb.Items.Add("PM") }
$script:TimeLoading = $false
function Set-ClockParts($h, $m, $ap, [datetime]$t) {
    $hh = $t.Hour % 12; if ($hh -eq 0) { $hh = 12 }
    $mm = $t.Minute.ToString("00")
    if (-not $m.Items.Contains($mm)) { [void]$m.Items.Add($mm); $m.Items.SortDescriptions.Add((New-Object System.ComponentModel.SortDescription("", "Ascending"))) }
    $h.SelectedItem = [string]$hh; $m.SelectedItem = $mm
    if ($t.Hour -lt 12) { $ap.SelectedItem = "AM" } else { $ap.SelectedItem = "PM" }
}
function Get-ClockTime($h, $m, $ap) {
    if ($null -eq $h.SelectedItem -or $null -eq $m.SelectedItem -or $null -eq $ap.SelectedItem) { return $null }
    $hh = [int]$h.SelectedItem % 12; if ($ap.SelectedItem -eq "PM") { $hh += 12 }
    return [datetime]::Today.AddHours($hh).AddMinutes([int]$m.SelectedItem)
}
function Format-ClockTime([datetime]$t) { return $t.ToString("h:mm tt", [Globalization.CultureInfo]::InvariantCulture) }
function Update-ClockPreview {
    if ($script:TimeLoading) { return }
    $a = Get-ClockTime $tmFromH $tmFromM $tmFromAP; $b = Get-ClockTime $tmToH $tmToM $tmToAP
    if (-not $a -or -not $b) { $tmPreview.Text = ""; $tmOk.IsEnabled = $false; return }
    if ($b -le $a) { $tmPreview.Text = "The end time must be after the start time."; $tmPreview.Foreground = [System.Windows.Media.Brushes]::Firebrick; $tmOk.IsEnabled = $false; return }
    $d = $b - $a; $len = [string][int][Math]::Floor($d.TotalHours) + " h"; if ($d.Minutes) { $len += " " + $d.Minutes + " min" }; if ($d.TotalHours -lt 1) { $len = [string]$d.Minutes + " min" }
    $tmPreview.Text = (Format-ClockTime $a) + " to " + (Format-ClockTime $b) + "   (" + $len + ")"
    $tmPreview.Foreground = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromRgb(15, 23, 42)); $tmOk.IsEnabled = $true
}
foreach ($cb in @($tmFromH, $tmFromM, $tmFromAP, $tmToH, $tmToM, $tmToAP)) { $cb.Add_SelectionChanged({ Update-ClockPreview }) }
function Set-ClockDuration([int]$minutes) {
    $a = Get-ClockTime $tmFromH $tmFromM $tmFromAP; if (-not $a) { return }
    $b = $a.AddMinutes($minutes); if ($b.Date -ne $a.Date) { $b = $a.Date.AddHours(23).AddMinutes(55) }
    Set-ClockParts $tmToH $tmToM $tmToAP $b; Update-ClockPreview
}
$tmD60.Add_Click({ Set-ClockDuration 60 }); $tmD90.Add_Click({ Set-ClockDuration 90 })
$tmD120.Add_Click({ Set-ClockDuration 120 }); $tmD180.Add_Click({ Set-ClockDuration 180 })
$btnTime.Add_Click({
    # open on the typed time, or 10:00 AM to 11:00 AM
    $a = [datetime]::Today.AddHours(10); $b = $a.AddHours(1)
    $mt = [regex]::Match($txtTime.Text, '(\d{1,2})[:.](\d{2})\s*([AaPp])\.?[Mm]\.?\s*(?:to|-|' + [char]0x2013 + ')\s*(\d{1,2})[:.](\d{2})\s*([AaPp])\.?[Mm]\.?')
    if ($mt.Success) {
        $f = { param($hs, $ms, $aps) $hh = [int]$hs % 12; if ($aps -match '[Pp]') { $hh += 12 }; [datetime]::Today.AddHours($hh).AddMinutes([Math]::Min(59, [int]$ms)) }
        $a = & $f $mt.Groups[1].Value $mt.Groups[2].Value $mt.Groups[3].Value
        $b = & $f $mt.Groups[4].Value $mt.Groups[5].Value $mt.Groups[6].Value
    }
    $script:TimeLoading = $true
    try { Set-ClockParts $tmFromH $tmFromM $tmFromAP $a; Set-ClockParts $tmToH $tmToM $tmToAP $b } finally { $script:TimeLoading = $false }
    Update-ClockPreview
    $popTime.IsOpen = $true
    [void]$tmFromH.Focus()
})
$tmOk.Add_Click({
    $a = Get-ClockTime $tmFromH $tmFromM $tmFromAP; $b = Get-ClockTime $tmToH $tmToM $tmToAP
    if (-not $a -or -not $b -or $b -le $a) { return }
    $txtTime.Text = (Format-ClockTime $a) + " to " + (Format-ClockTime $b)
    $popTime.IsOpen = $false
})
$tmCancel.Add_Click({ $popTime.IsOpen = $false })
$popTime.Add_KeyDown({ param($s, $e) if ($e.Key -eq "Escape") { $popTime.IsOpen = $false; $e.Handled = $true } })
$cmbExits.Add_SelectionChanged({ Mark-Dirty })
$chkStartCode.Add_Checked({ Mark-Dirty }); $chkStartCode.Add_Unchecked({ Mark-Dirty })
$cmbCOCount.Add_SelectionChanged({ if ($script:Loading) { return }; $script:Exam.COCount = [int]$cmbCOCount.SelectedIndex + 1; Fill-COItems; Mark-Dirty })
$pwd1.Add_PasswordChanged({ Mark-Dirty })
$pwd2.Add_PasswordChanged({ Mark-Dirty })

$window.Add_Closing({ param($s, $e)
    try { if (-not (Confirm-Discard)) { $e.Cancel = $true } } catch { }
})

# ---------------- start ----------------
[void]$script:Exam.Questions.Add((New-Question $true))
Show-Exam
Set-Status "Fill in the exam details, add Q.1 / Q.2 and their sub-parts, then generate the question paper and/or the exam room."
[void]$window.ShowDialog()

} catch {
    [void](Show-Msg ("$AppName could not start:`r`n`r`n" + $_.Exception.Message + "`r`n" + $_.InvocationInfo.PositionMessage) "Error")
}
