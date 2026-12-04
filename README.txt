===============================================================================
  EXAM ROOM BUILDER  -  create exam rooms without the command line
===============================================================================

WHAT IS IN THIS FOLDER
  Exam Room Builder.bat ..... double-click to open the faculty app
  ExamBuilder.ps1 ........... the faculty app (needed by the .bat)
  RoomTemplate\ExamRoom.ps1 . the student exam room every generated room uses
  Samples\ .................. a sample exam to try (password: demo@1234)

Works on Windows 10/11 as it is - nothing to install.

-------------------------------------------------------------------------------
1. CREATE AN EXAM
-------------------------------------------------------------------------------
  Double-click  "Exam Room Builder.bat".

  Exam details (left, top)
    Exam title, subject code, institution/department.
    Faculty password - type it in BOTH boxes (at least 6 characters). It is
      used to unlock a locked exam and to evaluate. Only a fingerprint of it is
      stored, so write it down somewhere safe - it cannot be recovered.
    Lock after N window exits - how many times a student may leave the exam
      window before the exam locks (leaving for ~1 second always locks).

  Questions (left, bottom)
    + Add question, Remove, Up / Down to change the order.

  Question editor (right)
    Title, answer type (Java, C, C++, Python, SQL or Theory/text), marks, CO,
    Bloom level, the question text, and the starter code the student's
    answer file begins with.
      Java: the starter code must contain  public class Name  (the default
      starter code does). Each Java question needs its own class name.
      SQL (Oracle-style, runs in SQLite - lab-setup installs it): two more boxes
        appear on the right.
        "Tables + sample data": your CREATE TABLE / INSERT script. It is loaded
          before the student's SQL every time it runs (always a fresh copy), so
          a student can SELECT, UPDATE or DELETE freely. Describe the tables in
          the question text - students do not see this script.
        "Correct answer": your SQL. Auto-checking compares the student's output
          with your answer's output on the same tables - no expected output to
          type. For INSERT / UPDATE / CREATE questions add test rows with a
          check query (e.g. SELECT COUNT(*) FROM patient) - it runs after the
          student's SQL and its output must match your answer's.
        Oracle style works: VARCHAR2, NUMBER(p,s), DATE, DESC table, FROM dual,
          USER_TABLES / ALL_TABLES / TAB, MINUS, SYSDATE, COMMIT, ROLLBACK,
          SAVEPOINT / ROLLBACK TO, SQL*Plus lines (SET SERVEROUTPUT ON, /).
          Constraints (PRIMARY KEY, FOREIGN KEY, NOT NULL, UNIQUE, CHECK), joins
          (inner, left, right, full, self), subqueries, EXISTS, UNION, INTERSECT,
          GROUP BY / HAVING, views, indexes, upper/lower/substr/instr/replace/
          round/trunc/ceil/power/mod/sqrt all work.
        NOT available: PL/SQL blocks, procedures, functions, packages, triggers
          with PL/SQL bodies, sequences, synonyms, ANY / ALL, users and GRANT,
          and Oracle's date functions (ADD_MONTHS, MONTHS_BETWEEN, NEXT_DAY,
          TO_CHAR, TO_DATE). Do not ask questions that need them.
        Your tables script and correct answer are checked for SQL errors when
        you generate the exam room.
    Picture (optional): "Add image..." attaches a PNG or JPG (max 4 MB) to the
      question - e.g. "study the picture and write an essay on it". The picture
      is printed under the question on the question paper, and students open
      it in the exam room with I (or F2 inside the editor).
    Test cases (optional): the input the program reads and the output it must
      print. Double-click a cell to edit. Test cases stay in YOUR exam file -
      they are never copied into the student room.

  Save / Save as stores the exam as  <name>.exam.json  - open it again
  later with Open to change it or to make a new version.

  Q.1 / Q.2 and sub-parts
    "+ Main question (Q)" starts Q.1, Q.2 ...; "+ Sub-part" adds (a), (b) ...
    to the current main question. The tick box "Starts a new main question"
    on each question does the same. Labels like Q.1(a) are worked out for you.

-------------------------------------------------------------------------------
1b. GENERATE THE QUESTION PAPER (GMIU format)
-------------------------------------------------------------------------------
  Fill in the "Question paper" tab (university, institute, examination,
  subject name, date (type it as dd-mm-yyyy or pick it from the calendar
  button next to it), semester, time (type it, or use the clock button: start,
  end or a duration such as 1 h 30), set, instructions, Bloom % weightage,
  number of COs). Give every question its CO and Bloom level (BL).
  Click "Question paper" and choose a folder. It writes:
    <code> <subject> Question Paper Faculty Set A.docx / .pdf
        - with Marks, CO and BL columns and the CO and Bloom distribution
          tables (all totals are calculated for you)
    <code> <subject> Question Paper Students Set A.docx / .pdf
        - the student version (Marks only)
  The PDF is made by Microsoft Word; without Word you still get the .docx.
  Test cases are never printed on the paper.

-------------------------------------------------------------------------------
2. GENERATE THE EXAM ROOM
-------------------------------------------------------------------------------
  Click "Generate exam room" and choose a folder. It creates:

    <exam>_StudentRoom\       give this to the students / lab PCs
    <exam>_StudentRoom.zip    the same thing as one zip file
    <exam>_FacultyTools\      KEEP THIS FOR YOURSELF (evaluation)

  Students double-click  Start_Exam.bat  inside the student room.

-------------------------------------------------------------------------------
3. DURING THE EXAM (student side)
-------------------------------------------------------------------------------
  - The exam window is maximized and kept on top. It is the classic console
    window (no tabs or split panes - a terminal tab would be a way out).
  - Leaving the window LOCKS the exam: the window shows EXAM VIOLATION and
    only the faculty password unlocks it (type U on the lock screen).
    Alt+Tab, the Windows key, Start, Win+R, Win+Tab, minimising, another app
    or window all count. Even if a student starts the room inside Windows
    Terminal, switching to another tab or pane counts as leaving.
  - The PC remembers a lock (and an open exam) of this exam, also outside the
    room folder: deleting the room's files or starting a fresh copy of the
    room does NOT remove a lock. Only the faculty unlock, the final submission
    or a faculty collect clears it. (If you test a room on your own PC and
    start a fresh copy of the same exam later, it opens locked - unlock it
    with the faculty password.)
  - When the exam starts (and after every unlock) the clipboard and the Win+V
    clipboard history are emptied, so nothing copied before can be pasted in.
    When a new student signs in, anything put into the room's answers folder
    beforehand (prepared answers, notes) is removed.
  - Programs that try to start other programs (command prompt, system(),
    os.system, ProcessBuilder ...), use the network, read files outside the
    exam folder, or hide code (eval, exec, __import__, reflection) are NOT run
    - with R and with F5. The student sees why; the attempt is logged.
  - The faculty log (shown in Evaluate) also gets a NOTICE when: text arrives
    faster than anyone can type (pasted or typed by a tool), a second screen
    is connected, or a remote-control / keyboard-automation app is running.
  - Closing the exam window (X, Alt+F4, shutting the PC down) or quitting with Q
    before the FINAL submit also counts as leaving: when the room is opened
    again it shows the lock screen with the reason. Answers are never lost -
    after the faculty unlocks it, the student continues where they were.
  - A question with a picture shows "press I to view it". The picture opens
    full screen INSIDE the exam (zoom with the mouse wheel or + / -, Esc goes
    back); F2 opens it from inside the editor. This does not count as leaving
    the exam, but switching to any other app while it is open still LOCKS the
    exam. Each time a picture is opened is written in the faculty log.
  - F5 INSIDE THE EDITOR: compile and run without leaving the code. The screen
    splits - code on the left, OUTPUT on the right. Compile errors are marked
    on their lines (red "!" next to the line number), the cursor jumps to the
    first one and the error text is shown at the bottom when the cursor is on
    that line; Ctrl+E goes to the next error. A Python or Java crash marks the
    line it happened on. While the program runs, the student types its input
    at the bottom of the output pane; Ctrl+C stops it, F6 switches between
    code and output, F4 hides the output pane. Needs the compiler on that PC.
  - R compiles and runs an answer if the compiler is installed on that PC
    (Java JDK, gcc/g++ for C/C++, Python). The program runs right inside the
    exam window like in a normal terminal: it shows its prompts and the student
    types the input when it asks. Ctrl+C stops the program (never the exam);
    it is stopped automatically after 2 minutes. R again runs it again.
  - New code questions start with a ready skeleton for their language
    (imports, main, reading input) - "Insert default starter code" in the app.
  - S is the FINAL submission (the student types SUBMIT): the answers are sealed
    (encrypted) into  <enrollment>_<subject>.examsub  and the exam room then
    REMOVES itself from the PC (answers, logs, the room). Only the sealed file
    and a "hand this file to your faculty" note remain. Students cannot open or
    change the sealed file - only Exam Room Builder (with the faculty password).
  - RECEIPT CODE: when the file is sealed (final submit or faculty collect) the
    room shows a receipt code like  3F9A-77C2-0B1E-D4A8  - the start of the
    file's SHA-256 fingerprint. It is also written in
    HAND_THIS_FILE_TO_YOUR_FACULTY.txt. Ask students to note it down.
    The Evaluate window, each evaluation sheet and the class marks sheet show
    the receipt code and full SHA-256 of the exact file that was marked. If a
    student later disputes their marks, compare the codes: if they match, the
    file you marked is byte for byte the file the student submitted.
  - Faculty "collect now": in the room press F (or X on the lock screen), type
    the faculty password, then REMOVE - the answers so far are sealed and the
    room is removed. Use it for a student who does not submit.
  - EXAM FILES ARE SEALED: the room program carries the fingerprint of its
    exam.json. If a student changes exam.json (e.g. puts in their own unlock
    password, allows more window exits, removes the submission key) the room
    REFUSES to start and writes the attempt into the faculty log - it still
    shows at evaluation even if the original file is put back. exam.json holds
    only a salted, slow (PBKDF2) value of the faculty password, so the password
    cannot be guessed from it. Evaluate also flags a changed room program and a
    plain (unsealed) zip handed in instead of the sealed .examsub.
    Rooms generated BEFORE this version are not sealed - generate them again.
  - EXAM START CODE (optional - tick "Start code" next to "Lock after"): the
    questions in the student room are ENCRYPTED, so nobody can read them from
    exam.json before the exam, even with the room zip in hand. Generating the
    room shows a code like  7KQ4-M2XP  (also in _FacultyTools\START_CODE.txt and
    in your exam file). Announce it when the exam STARTS - e.g. write it on the
    board. The room asks for it once per PC (small letters and spaces are fine);
    a restart on the same PC does not ask again. More than 5 wrong codes before
    the right one are noted in the faculty log. Generating again makes a NEW code.

-------------------------------------------------------------------------------
4. EVALUATE (in the app - recommended)
-------------------------------------------------------------------------------
  Open the exam in Exam Room Builder, click "Evaluate submissions", then
  "Choose submissions" and pick a student's sealed .examsub file: every
  submission in that folder is opened - also inside sub-folders (e.g. you
  collected the whole student-room folders); the same file collected twice
  counts once. "Folder..." opens a whole folder instead, and you can also drag
  the file or folder from File Explorer onto the Evaluate window.
  Open the exam file the room was generated from - it holds the key that opens
  the sealed files (the app saves it right after generating the room; a copy is
  in the _FacultyTools folder). Type the faculty password once - it
  unlocks this exam's key. Student rooms that were NOT submitted yet (no sealed
  file) are reported: the student must do S + SUBMIT, or collect it with F. A file that was changed after
  sealing is shown as ERROR (TAMPERED); two files with the same enrollment
  number are shown as DUPLICATE.
    - Every student is listed with status (Submitted / LOCKED), window exits,
      whether they used this exact exam version, and their marks so far.
    - "Run tests for ALL students" compiles/runs every code answer against your
      hidden test cases and SUGGESTS marks (marks x tests passed). You can
      change any mark. Theory answers are marked by hand.
    - "Run code" (F5) runs the selected answer YOURSELF, next to its code: the
      output pane opens on the right, you type the program's input at the
      bottom (Enter sends it, "End input" = Ctrl+Z) and see exactly what the
      student's program does. Compile errors are marked on their lines (red !
      next to the line number), the message of the line is shown under the
      code, Ctrl+E goes to the next error; a Python or Java crash marks the
      line it happened on. Stop (Ctrl+C) ends the program, F4 hides the pane.
      It runs a COPY - the student's sealed answer is never changed. A program
      is stopped automatically after 2 minutes.
    - A test that Windows refuses to run (e.g. Smart App Control blocking a
      compiled C/C++ answer) is shown as "could not run" - it never counts as
      a fail; mark that answer by hand or run the tests again.
    - "Save marks" keeps your marks (marks_<exam>.json in that folder), writes
      evaluations\<enrollment>_evaluation.txt (with your remarks), and updates
      ONE class marks sheet  <subject>_<exam>_marks.csv  - all students, one row
      each (marks per question, total, status, window exits). Opens in Excel.
      Marks stay with the faculty - never put into a student's file.
    - "Export marks sheet" saves a copy of that class sheet anywhere you like.
  Running tests needs the compiler on YOUR PC (Java JDK, gcc/g++, Python).

  The generated  <exam>_FacultyTools\  folder holds the full exam (.exam.json,
  with the test cases and the protected key). Keep it - without it (or your
  saved exam file) the sealed submissions of that exam cannot be opened.
  If you change the faculty password, the app asks for the old one and moves
  the key over, so earlier sealed files still open with the new password.

-------------------------------------------------------------------------------
SETTING UP LAB PCs (Windows 10 and 11)
-------------------------------------------------------------------------------
  The exam room itself needs nothing installed. To let students RUN their
  code (F5 / R), each PC needs the compilers. Open PowerShell as
  Administrator (right-click Start > Terminal (Admin)) and paste this ONE line
  - it installs Python 3.13, Java JDK 21 and GCC/G++ for all users:

  foreach ($id in 'Python.Python.3.13','EclipseAdoptium.Temurin.21.JDK','BrechtSanders.WinLibs.POSIX.UCRT') { winget install -e --id $id --scope machine --silent --accept-package-agreements --accept-source-agreements }; $g = Get-ChildItem "$env:ProgramFiles\WinGet\Packages" -Recurse -Filter gcc.exe -ErrorAction SilentlyContinue | Where-Object FullName -like '*WinLibs*\mingw64\bin\gcc.exe' | Select-Object -First 1; if ($g) { robocopy (Split-Path $g.DirectoryName) C:\WinLibs\mingw64 /E /NFL /NDL /NJH /NJS | Out-Null; $p = [Environment]::GetEnvironmentVariable('Path','Machine'); [Environment]::SetEnvironmentVariable('Path', 'C:\WinLibs\mingw64\bin;' + (($p -split ';' | Where-Object { $_ -and $_ -notlike '*WinLibs*' }) -join ';'), 'Machine') }; 'Done - open a NEW window and check:  py --version ; javac -version ; gcc --version ; g++ --version'

  Windows 10: if "winget" is not found, first install "App Installer" from
  the Microsoft Store. Try one lab PC with a test room before the exam.
  GCC is copied to C:\WinLibs: this GCC cannot build programs from a folder whose
  name has a space (C:\Program Files). Without internet: use the lab-setup folder
  (offline installer on a pen drive, see lab-setup\README.txt).

-------------------------------------------------------------------------------
LIMITS
-------------------------------------------------------------------------------
  The anti-cheat runs on the student's own PC: it blocks, deters and records,
  but software cannot fully protect itself on a PC the student controls.
  What it CANNOT stop (so supervise for these):
    - A student who changes the room's own program file (ExamRoom.ps1) or
      deletes this PC's lock record in the registry (regedit) - both need
      leaving the exam first, which is already recorded and locks the exam.
    - A phone, a printed note or another person next to the student.
    - Notes on a second screen (it is reported, not blocked) and a cleverly
      disguised program (the check is strong, not perfect).
    - Internet access from a student's program written in a way the check
      does not recognise - turn off the internet on lab PCs during exams.
  For high-stakes exams also use Windows Kiosk mode / Assigned Access or
  Safe Exam Browser, a standard (non-admin) Windows account for students, and
  block regedit / Task Manager with the lab's group policy.

-------------------------------------------------------------------------------
TRY IT FIRST
-------------------------------------------------------------------------------
  1. Right-click the downloaded zip > Properties > tick 'Unblock' > OK, then
     extract the whole folder.
  2. Double-click 'Exam Room Builder.bat'.
  3. Open... > Samples\ComputerNetworks_Sample.exam.json  (password: demo@1234)
  4. Generate question paper... / Generate exam room... / Evaluate submissions...
  For your own exams set YOUR OWN password, and keep your saved exam file -
  it is the only key that opens your students' sealed submissions.
