EXAM ROOM BUILDER - LAB PC SETUP (offline)
==========================================

What it does
  Makes a lab PC ready for students to run their code in the exam room (F5 / R),
  WITHOUT internet, for all users:
    - Python 3.13.17               (python.org, signed by the Python Software Foundation)
    - Java JDK 21 - Eclipse Temurin (adoptium.net, signed by the Eclipse Foundation)
    - GCC / G++ 16.2 for C and C++  (WinLibs, unpacked to C:\WinLibs - a folder without spaces)
    - SQLite 3.54 for SQL questions (sqlite.org, one small program, unpacked to C:\ExamTools\SQLite)

  Already installed? SKIPPED. The tool first looks at what the PC already has and
  shows its version; only what is missing is installed:
    - Python : skipped if Python 3 is there (an old Python 2 does not count)
    - Java   : skipped if the JDK (javac) is there - Java without javac does not count
    - C/C++  : skipped if BOTH gcc and g++ are there AND really compile a test program
               (a GCC that cannot compile - e.g. in C:\Program Files - is replaced)
    - SQLite : skipped if sqlite3 3.37 or newer is there (older ones lack the safe mode)
  If nothing is missing it says so and does not even ask for administrator rights.

How to use (on each lab PC, Windows 10 or 11, 64-bit)
  1. Plug in this pen drive.
  2. Double-click  Install_Compilers.bat  (click "Yes" if Windows asks for
     administrator rights).
  3. Wait a few minutes. At the end every line should say OK:
       py, javac, java, gcc, g++, sqlite3
  4. Close the window. Open the exam room as usual.

Only check a PC (installs nothing, no administrator rights)
  Double-click  Check_Compilers.bat  - six OK lines = the PC is ready.

Check the pen drive itself (installs nothing)
  Open PowerShell in this folder and run:
     powershell -ExecutionPolicy Bypass -File .\Install_Compilers.ps1 -Check
  It verifies every installer against its official SHA-256 fingerprint and
  test-compiles a C and a C++ program and runs an SQL query from a temporary folder.

Install everything even if it is already there
     powershell -ExecutionPolicy Bypass -File .\Install_Compilers.ps1 -Force
  (run in an Administrator PowerShell window)

Files
  installers\python-3.13.17-amd64.exe
  installers\OpenJDK21U-jdk_x64_windows_hotspot_21.0.13.1_2.msi
  installers\winlibs-x86_64-posix-seh-gcc-16.2.0-mingw-w64ucrt-14.0.0-r3.zip
  installers\sqlite-tools-win-x64-3540100.zip
  Install_Compilers.bat / Install_Compilers.ps1   - the installer (offline, silent)
  Check_Compilers.bat                              - only checks this PC

GETTING THE INSTALLERS (they are not in this repository - put them in an 'installers' folder
next to these scripts; the tool checks each one against its official SHA-256 fingerprint):
  https://www.python.org/ftp/python/3.13.17/python-3.13.17-amd64.exe
      SHA-256 5DA012101BA2E17113A9A1CD901E9CE1441086F2B7ECB5DE06EC94163899A190
  https://github.com/adoptium/temurin21-binaries/releases/download/jdk-21.0.13.1+2/OpenJDK21U-jdk_x64_windows_hotspot_21.0.13.1_2.msi
      SHA-256 24742E4539F122F0427E33B195C96C93A5369DA1F5DA95F642825CE3813FF815
  https://github.com/brechtsanders/winlibs_mingw/releases/download/16.2.0posix-23.1.3-14.0.0-ucrt-r3/winlibs-x86_64-posix-seh-gcc-16.2.0-mingw-w64ucrt-14.0.0-r3.zip
      SHA-256 3C69305081E4A647144339A936244FCF7D3D9E558319E1AD7BE2CD2886D4B6A1
  https://sqlite.org/2026/sqlite-tools-win-x64-3540100.zip
      SHA-256 FB20997ADE5583A5FBF1E36DB7BC3C82C9416B3F314F16961E1572AA4E49487D
      (sqlite.org lists its SHA3-256: e171f3993a992edf076746926dd52b5e2ebfabaee38818e74987e1d8112ab987)
  (the same links and fingerprints as Microsoft's winget catalogue)
