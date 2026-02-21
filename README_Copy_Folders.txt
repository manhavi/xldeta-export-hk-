HK HUB - OV & Round Shape Folder Copy
=====================================

Requirements: Windows 7 or later. No extra software. Uses built-in PowerShell and Robocopy.

How to run:
  - Double-click Run_Copy_Folders.bat
  - Or open CMD in this folder and type: Run_Copy_Folders.bat
  - If you opened PowerShell in this folder, type: .\Run_Copy_Folders.bat
    (PowerShell needs .\ before the file name)

What it does:
  - Reads folder names from Column A of OV.xlsx and Round Shap.xlsx
  - Scans all drives on the computer (C:, D:, E:, etc.) to find these folders
  - Copies found OV folders to HK HUB\OV 1\
  - Copies found Round Shape folders to HK HUB\Round shap 1\
  - If a folder is already copied (same file count and size), it skips to save time
  - Large copies are supported (e.g. 60000+ folders); Robocopy retries on failure
  - Folders not found: CopyLogs\Folders_Not_Found_OV.txt and Folders_Not_Found_RoundShape.txt
  - Copy failed (e.g. disk error): CopyLogs\Copy_Failed_OV.txt and Copy_Failed_RoundShape.txt
  - After copy, verifies every folder (file count + total size) and writes CopyLogs\Verification_Report.txt (VERIFICATION RESULT: ALL OK or list of failed)

What is in the Excel files (what we search for):
  - OV.xlsx: Column A = folder names (e.g. 250272-44, 250275-9). Category: OV list. Script searches entire PC for folders with these exact names and copies them into "OV 1".
  - Round Shap.xlsx: Column A = folder names (e.g. 255117-1, 255076-2). Category: Round Shape list. Script searches entire PC and copies found folders into "Round shap 1".

First run:
  First time it will scan all drives to build an index. That can take a long time. Result is saved in FolderIndex.dat. Next runs use this file.
  Agar "Not found" bahut zyada aaye aur index me kam names dikhe (e.g. "index now has 1 unique names"), to Run_Copy_Folders.bat pe Right-click -> Run as administrator se chalaye. Phir FolderIndex.dat delete karke dubara run kare taaki puri drive dubara scan ho.

To rescan (e.g. after adding a new drive):
  Delete FolderIndex.dat in this folder, then run Run_Copy_Folders.bat again.

Logs (all in HK HUB\CopyLogs\):
  - Progress_Log.txt
  - Folders_Not_Found_OV.txt / Folders_Not_Found_RoundShape.txt
  - Copy_Failed_OV.txt / Copy_Failed_RoundShape.txt (only if some copies failed)
  - Verification_Report.txt

Keep OV.xlsx and Round Shap.xlsx in this same folder when running.

----------------------------------------------------------------------
Code run nahi ho raha? (Troubleshooting)
----------------------------------------------------------------------
1. ZIP se extract kiya hai?
   - Sab files EK HI folder me honi chahiye: CopyFoldersFromExcel.ps1,
     Run_Copy_Folders.bat, OV.xlsx, Round Shap.xlsx, README. Bat file ko
     isi folder se run kare (double-click ya CMD me usi folder me jakar).

2. "File not found" / Excel file nahi mili?
   - OV.xlsx aur Round Shap.xlsx dono isi folder me honi chahiye jahan
     CopyFoldersFromExcel.ps1 hai. Naam exact hona chahiye (Round Shap.xlsx
     me space hai).

3. Excel files band karo
   - OV.xlsx ya Round Shap.xlsx agar Excel me open hai to script read nahi
     kar payegi. Dono band karke dubara Run_Copy_Folders.bat chalaye.

4. Windows ne block kiya (Unblock)
   - ZIP internet se download ki to Windows in files ko block kar sakta hai.
     File pe Right-click -> Properties -> bottom me "Unblock" checkbox
     agar hai to lagaye -> OK. Bat aur PS1 dono pe kare.

5. Antivirus
   - Koi antivirus PowerShell ya script run block kar raha ho to usme
     exception add kare ya temporarily disable karke try kare.

6. Window jaldi band ho jati hai?
   - Script end me "pause" karti hai, matlab window open rehni chahiye.
     Agar phir bhi band ho jaye to CMD khol ke us folder me jaye:
     cd /d "C:\path\to\HK HUB"
     Run_Copy_Folders.bat
     Jo error aaye wahi dikhega.

7. Sahi folder se run kar rahe ho?
   - Bat run karte hi "Running from folder: ..." dikhega. Wo path wahi
     hona chahiye jahan OV.xlsx aur Round Shap.xlsx hain.
