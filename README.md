# Exam Room Builder

A Windows app for teachers to **create exams, print GMIU-style question papers, run them in a
locked-down exam room on lab PCs, and evaluate the sealed submissions** - without using the command line.

> **Code signing policy:** Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by
> [SignPath Foundation](https://signpath.org). See the [code signing policy](CODE_SIGNING_POLICY.md).

## Features

- **Exam editor** - Q.1, Q.2 ... with sub-parts (a), (b) ...; marks, Course Outcome (CO) and Bloom level per part;
  answer types: theory, Java, C, C++, Python; ready starter code and hidden test cases for code questions;
  optional **picture** per question (PNG/JPG).
- **Question paper** - faculty version (Marks / CO / BL columns, CO and Bloom distribution tables, all totals
  calculated) and student version, as Word `.docx` and PDF (PDF through Microsoft Word); pictures are printed;
  calendar and clock for the date and time.
- **Exam room for students** - full-screen answer editor inside the exam window; **F5 compiles and runs the
  code next to it** (errors marked on their lines, output and input in a side pane); pictures open full screen
  inside the exam; leaving the window (Alt+Tab, another app), closing it or
  quitting **locks the exam** until
  the faculty unlocks it; programs that try to cheat (run commands, read files elsewhere, use the network)
  are not run, pasting text copied before the exam is impossible, and the PC remembers a lock.
- **Sealed submissions** - the final submission is encrypted (AES-256 + RSA-3072, tamper-evident); the student
  gets a **receipt code** (SHA-256 fingerprint of the sealed file); afterwards the exam room **removes itself**
  from the student's PC. Only the faculty app (with the faculty password) can open the file.
- **Evaluation** - **Run code** runs any answer next to its code (live output, typed input, errors marked on their
  lines); runs the hidden test cases, suggests marks, flags tampered / duplicate / locked submissions,
  shows each file's receipt code, and keeps **one class marks sheet** (CSV for Excel).

## Requirements

- Windows 10 or Windows 11 (Windows PowerShell 5.1 and .NET Framework 4.5+ are built in)
- Microsoft Word - only for the PDF question papers (`.docx` works without it)
- Java JDK / gcc / Python - only to run programming answers. For lab PCs, [`lab-setup/`](lab-setup/README.txt) is an
  offline installer that installs Python, Java JDK and GCC/G++ for all users and skips what a PC already has.

## Quick start

1. Download the latest release, or this repository as a ZIP.
   If you downloaded a ZIP: right-click it > **Properties** > tick **Unblock** > OK, then extract it.
2. Run **`Exam Room Builder.exe`** (signed release) or double-click **`Exam Room Builder.bat`**.
3. Try the sample: **Open...** > `Samples/ComputerNetworks_Sample.exam.json` (password `demo@1234`).

See [README.txt](README.txt) for the full guide for faculty.

## Uninstall

Exam Room Builder does not install anything into Windows and changes no system settings.
To remove it completely:

1. Delete the folder you extracted (or `Exam Room Builder.exe`).
2. Delete `%LOCALAPPDATA%\ExamRoomBuilder` (only created by the `.exe`: its unpacked app files).
3. Optionally delete `Documents\Exam Room Builder` (the sample exams and README copied there by the `.exe`).

Your own exams, papers, exam rooms and marks are ordinary files in the folders you chose - delete them
only if you no longer need them. A generated student exam room removes itself after the final submission.

## Limits

The exam room is software on the student's own PC: it deters and records, but cannot stop a determined
expert. For high-stakes exams also use Windows Kiosk mode / Assigned Access or Safe Exam Browser.

## Building

`powershell -ExecutionPolicy Bypass -File launcher/build.ps1` builds `Exam Room Builder.exe` with the
C# compiler that comes with Windows. `tests/run-tests.ps1` runs the automated tests.
Release builds are made and signed by GitHub Actions - see [CODE_SIGNING_POLICY.md](CODE_SIGNING_POLICY.md).

## License

[MIT](LICENSE)
