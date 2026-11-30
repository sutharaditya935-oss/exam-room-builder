# From this folder to a signed `Exam Room Builder.exe`

## 1. Your details

Already filled in: `LICENSE` (ADITYA) and `CODE_SIGNING_POLICY.md` (@sutharaditya935-oss).

## 2. Put it on GitHub (public repository) - done: https://github.com/sutharaditya935-oss/exam-room-builder

1. Create a GitHub account (or use yours) and turn on **two-factor authentication**
   (Settings > Password and authentication) - SignPath requires it.
2. Create a new **public** repository, e.g. `exam-room-builder`, without a README.
3. Upload this folder. Easiest without installing anything: on the empty repository page click
   **uploading an existing file**, drag in everything from this folder **including the hidden
   `.github`, `.signpath` folders and the `.gitignore` / `.gitattributes` files**, and commit.
   (Or install GitHub Desktop / Git and push the folder.)
4. Open the **Actions** tab: the `build` workflow runs the tests on Windows Server 2022
   (Windows 10 generation) and Windows Server 2025 (Windows 11 generation) and builds
   `Exam Room Builder.exe` (unsigned) as a downloadable artifact. All jobs should be green.

## 3. Apply to SignPath Foundation (free for open source)

1. Go to <https://signpath.org> and apply for the open-source program with the repository URL.
2. They review it (it can take a while; they may ask for references or a release history).
3. Turn on two-factor authentication in SignPath too.

## 4. After approval - connect GitHub

In SignPath:
1. Add the predefined **Trusted Build System "GitHub.com"** to the organization and link it to the project.
2. Project slug: `exam-room-builder`; signing policy slug: `release-signing`.
3. Artifact configuration slug `initial` - paste `.signpath/artifact-configuration.xml`.
4. Create an API token for a user with *submitter* permission.

In GitHub (repository > Settings > Secrets and variables > Actions):
- **Secret** `SIGNPATH_API_TOKEN` = the API token
- **Variable** `SIGNPATH_ORGANIZATION_ID` = your SignPath organization ID
- **Variable** `SIGNPATH_ENABLED` = `true`

## 5. Make a signed release

Create a tag/release named `v1.0.0` (Releases > Draft a new release > new tag `v1.0.0`).
The workflow builds, tests and submits the exe to SignPath; approve the request in SignPath;
the signed exe appears as the `ExamRoomBuilder-signed` artifact of that workflow run.

Windows will show **"SignPath Foundation"** as the publisher.

## Notes

- Never commit real exams, student submissions or marks - `.gitignore` already excludes them.
- The sample exam uses the demo password `demo@1234`; your own exams use your own password.
