HK HUB - OV & Round Shape Folder Copy
=====================================

Requirements: Windows 7 or later. No extra software. Uses built-in PowerShell and Robocopy.

How to run:
  Double-click Run_Copy_Folders.bat
  (Or open CMD in this folder and type: Run_Copy_Folders.bat)

What it does:
  - Reads folder names from Column A of OV.xlsx and Round Shap.xlsx
  - Scans all drives on the computer (C:, D:, E:, etc.) to find these folders
  - Copies found OV folders to HK HUB\OV\
  - Copies found Round Shape folders to HK HUB\Round shape\
  - If a folder is already copied (same file count and size), it skips to save time
  - Large copies are supported (e.g. 60000+ folders); Robocopy retries on failure
  - Folders not found: CopyLogs\Folders_Not_Found_OV.txt and Folders_Not_Found_RoundShape.txt
  - Copy failed (e.g. disk error): CopyLogs\Copy_Failed_OV.txt and Copy_Failed_RoundShape.txt
  - After copy, verifies every folder (file count + total size) and writes CopyLogs\Verification_Report.txt (VERIFICATION RESULT: ALL OK or list of failed)

First run:
  First time it will scan all drives to build an index. That can take a long time. Result is saved in FolderIndex.dat. Next runs use this file.

To rescan (e.g. after adding a new drive):
  Delete FolderIndex.dat in this folder, then run Run_Copy_Folders.bat again.

Logs (all in HK HUB\CopyLogs\):
  - Progress_Log.txt
  - Folders_Not_Found_OV.txt / Folders_Not_Found_RoundShape.txt
  - Copy_Failed_OV.txt / Copy_Failed_RoundShape.txt (only if some copies failed)
  - Verification_Report.txt

Keep OV.xlsx and Round Shap.xlsx in this same folder when running.
