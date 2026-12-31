Visual Health Clinic Tools - v2.27.6
====================================
Full Electron project for local clinic workflows (Referral Follow-Up,
Initial Contact & New Patient Setup, Schedule Incomplete, Payment Tracking,
Exam Cancelations, Waitlist, Weekly Report, and Monthly Report).

WINDOWS (Node.js 22.22.2+, 24.15.0+, or 26+):
1. Extract or clone this repository to a directory, keeping the folder structure.
2. Run VALIDAR_SEM_BUILD.bat to check integrity, dependencies, audit policy, and tests.
3. If successful, run BUILD_WINDOWS.bat (or ATUALIZAR_RAPIDO.bat to pull, validate, and rebuild).
4. Portable EXE is created at dist\VHLC Clinic Tools.exe.
5. Close Excel and test any new build with a COPY of the clinic data folder first.

DATA SAFETY:
- The existing production `data` folder is preserved across updates and can be
  selected or switched at any time in Settings without overwriting existing files.
- Never commit patient data, backups, or local configuration files to Git.

The repository includes source and build scripts, not a prebuilt Windows EXE.
See docs/RELEASE_V2_26_8.md for historical release notes.
