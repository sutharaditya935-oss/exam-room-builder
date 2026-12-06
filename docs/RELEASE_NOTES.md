**Exam Room Builder** - create exams, print GMIU-style question papers, run them in a locked exam room on
lab PCs, and evaluate the sealed submissions. Windows 10 and 11, nothing to install, no internet connection.

## What's new in v0.1.9

- **Fix: the exam-room editor no longer gets stuck "autosaving" or wrongly reports low disk space.**
  On some PCs - where antivirus, Windows Search, OneDrive or a backup tool briefly touches the file as
  it is written - the editor's save could fail to complete even though the disk was fine. The status
  line then stayed on "modified - autosaving", and pressing Ctrl+S showed a "free disk space" message
  and could drop the student back to the menu. Saving is now reliable: it completes normally on those
  PCs, and the disk-space message appears only when the disk is genuinely full. **Recommended for
  anyone who downloaded v0.1.8.**

## v0.1.8

- **Sealed exam rooms.** One **exam code**, typed when you generate the room, locks the whole
  room - both the questions (`exam.json`) and the exam-room program are encrypted into a single
  file and cannot be read or edited until you announce the code at the start of the exam. The
  student types the code once; the room unlocks, runs, and removes itself after the final submit.
- **Never lose answers to a crash.** The room now keeps a private backup of each saved answer on
  the PC and restores it automatically if the PC loses power, the window is closed, or the room is
  restarted - the student picks up their saved work. The backup is removed on the final submit.
- **"Room won't start" self-fix in every room.** Each student room now ships `Repair_PATH`, a
  one-click fix for the PowerShell / PATH problems that occasionally stop a room starting on a lab PC.
- **Reliability and fairness fixes:** a saved answer is never truncated by a full disk; a submission
  is never deleted before it is safely copied out; the editor no longer freezes if a program ignores
  its input; SQLite answers compare correctly; grading can't hang on a stuck program; the whole-class
  marks sheet is written safely; and a program that prints the right output but then crashes is
  flagged for the faculty.

## v0.1.7

- **Database exams - SQL and PL/SQL.** Two new answer types: **Oracle SQL / PL/SQL**
  (runs on Oracle Database XE through a locked `EXAM_USER` sandbox account - no HOST, file
  or network access) and **SQLite** practice SQL. Students write and run queries right in
  the exam room; the F5 split view shows their code on the left and the live result on the
  right, exactly like C, Java and Python. The faculty's correct answer and any hidden checks
  stay in the exam file and never reach the students.
- **Tamper-proof submissions.** Every sealed submission records a fingerprint of the exam and
  of the exam-room program. In **Evaluate**, a submission whose exam file or room was changed
  is flagged, and an unsealed file is called out.
- **Smoother Evaluate.** When the submissions you open belong to an exam that is not open in
  the app, it finds and opens the right exam file for you automatically - no "no key to open
  them" dead end.
- **Optional start code** to gate entry to the exam room, a **Win+V clipboard-history guard**,
  and PATH fixes so the compilers are always found inside the locked room.
- Two more sample exams (Cyber Security, Data Structures) and a SQLite step in the lab-PC setup tool.

## v0.1.6

- **Lab PC setup tool** (`lab-setup` folder, also inside `ExamRoom_Software.zip`): an offline installer for
  Python 3.13, Java JDK 21 and GCC/G++ for all users. What a PC already has is **skipped and its version shown**
  (Python 3, a JDK with `javac`, both `gcc` and `g++`); only what is missing is installed. Every installer is
  checked against its official SHA-256 fingerprint. `Check_Compilers.bat` only checks a PC. The installers are
  not in the zip - `lab-setup/README.txt` lists the official download links.

## v0.1.5

- **Windows 10 and 11:** `Start_Exam.bat` opens the exam room in the classic console window that every
  Windows 10 and 11 PC has, with a fallback to plain PowerShell (also safe for folder names with brackets).
- Every build now tests the exam room on a Windows 10-generation and a Windows 11-generation machine:
  the room starts and waits for the student, its protections work.
- `README.txt` has a one-line PowerShell command that installs Python, Java JDK and GCC/G++ on lab PCs.

## v0.1.4

**Exam room hardened against cheating** (39 attack tests, all defeated):
- The room opens in the classic console window: no Windows Terminal tabs or split panes. Started inside
  Windows Terminal anyway, switching to another tab or pane locks the exam.
- The PC remembers a lock: deleting the room's files or starting a fresh copy of the room no longer removes it.
- Clipboard and Win+V history are emptied when the exam starts; files planted in the room before the exam
  (prepared answers, notes) are removed when a student signs in.
- Student programs that start other programs, use the network, read files outside the exam folder or hide
  code (eval, exec, __import__, reflection) are not run; the attempt is logged.
- Faculty log notices: text arriving faster than anyone can type, a second screen, remote-control or
  keyboard-automation apps.
- Also: the student-room clock was removed; Ctrl+S in the student editor saves again (it used to pause the
  window and swallow the next key); "Q.10" no longer wraps on question papers.

## v0.1.3

- **Live clock in the student exam room:** the time (to the second) at the top right of every exam screen and
  in the editor, plus in the window title. It reads the PC clock and keeps ticking while students type, code
  compiles or a program runs. Make sure the lab PCs show the right time (Set time automatically).
- **Fix:** Ctrl+S in the student editor now saves. Before, Windows treated it as "pause output": nothing was
  saved and the next key the student pressed was lost.

## v0.1.2

- **Run code in Evaluate:** the faculty can compile and run a student's answer right next to its code, like F5
  in the exam room: live output, type the program's input, Stop, compile errors marked on their lines, Python /
  Java crashes marked on the line they happened. It runs a copy - the sealed answer is never changed.
- **Calendar** next to the question paper date (writes dd-mm-yyyy) and **clock** next to the time (start, end or
  a duration such as 1 h 30 - writes "10:30 AM to 12:00 PM").

## v0.1.1

- Choosing the submissions folder in **Evaluate** works again: the Windows folder picker (with address bar,
  Quick access and Downloads) now opens in front of the window. The same picker is used for **Question paper**
  and **Generate exam room**.
- A submissions folder (or one sealed `.examsub` file) can be dragged onto the Evaluate window.

## Downloads

| File | What it is |
|---|---|
| `Exam.Room.Builder.exe` | The whole app in one file. Double-click to start. |
| `ExamRoom_Software.zip` | The same app as plain scripts. Extract it and double-click `Exam Room Builder.bat` (use this if Windows blocks the `.exe`). |

**This release is not code-signed yet.** Windows SmartScreen or Smart App Control may warn about or
block the `.exe` until signed releases are available; the `.zip` works in the meantime. If you downloaded
the zip: right-click it > Properties > tick **Unblock** > OK, then extract it.

## What it does

- Exam editor: main questions with sub-parts, marks, CO and Bloom level, theory / Java / C / C++ / Python
  answers, starter code, hidden test cases, optional pictures.
- Question paper: faculty and student versions as Word `.docx` and PDF.
- Exam room: full-screen editor, run code with F5 (errors marked on their lines), leaving / closing the
  window locks the exam, sealed encrypted submission with a receipt code, the room removes itself.
- Evaluation: runs the hidden tests, suggests marks, detects tampered / duplicate submissions, one class
  marks sheet (CSV).

Try it: open `Samples/ComputerNetworks_Sample.exam.json` (password `demo@1234`). Full guide: `README.txt`.

## Code signing policy

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by
[SignPath Foundation](https://signpath.org) (once approved). See the
[code signing policy](https://github.com/sutharaditya935-oss/exam-room-builder/blob/main/CODE_SIGNING_POLICY.md).

Privacy: this program will not transfer any information to other networked systems unless specifically
requested by the user or the person installing or operating it.
