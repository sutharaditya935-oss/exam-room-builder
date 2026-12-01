**Exam Room Builder** - create exams, print GMIU-style question papers, run them in a locked exam room on
lab PCs, and evaluate the sealed submissions. Windows 10 and 11, nothing to install, no internet connection.

## What's new in v0.1.3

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
