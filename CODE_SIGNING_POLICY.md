# Code signing policy

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org).

## What is signed

Only `Exam Room Builder.exe`, built from the source code in this repository by the
[GitHub Actions workflow](.github/workflows/build.yml) on GitHub-hosted runners. Nothing is
signed that was built on a personal computer. The signed file contains exactly the scripts
in this repository (`ExamBuilder.ps1`, `RoomTemplate/ExamRoom.ps1`, `README.txt` and `Samples/`).

## Team roles

| Role | Members |
|---|---|
| Committers and reviewers | [@sutharaditya935-oss](https://github.com/sutharaditya935-oss) |
| Approvers (approve every signing request) | [@sutharaditya935-oss](https://github.com/sutharaditya935-oss) |

All team members use multi-factor authentication for GitHub and SignPath.
Every release signing request is approved manually by an approver.

## Privacy policy

This program will not transfer any information to other networked systems unless specifically
requested by the user or the person installing or operating it.

Everything stays on the computer it runs on:

- exams, question papers, student answers, sealed submissions and marks are ordinary files
  in folders the user chooses;
- the faculty password is never stored - only a SHA-256 fingerprint of it, and a key protected with it;
- Microsoft Word is used locally (only to save the question papers as PDF);
- the program does not connect to the internet.
