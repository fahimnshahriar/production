MN PRODUCTION DATABASE - WINDOWS PROGRAM (tray application)
===========================================================

WHAT IT DOES
  - Starts by itself when you sign in to Windows (no administrator rights needed) and starts hidden:
    no window opens, only an icon near the clock.
  - Runs all day in the background. Every 60 seconds it looks at the Excel production files (.xlsx / .xlsm)
    in the watch folder. Only files that changed are read. New rows are added to the database and changed rows
    (for example an unload time filled in later) are updated. Rows are recognised by DATE + MACHINE + BATCH NO +
    LOAD TIME, so saving the same file again never creates duplicates.
  - Tray icon (beside the clock):  green = up to date   blue = scanning   amber = paused   red = a file could not be read.
    Hover the icon to see the number of rows and the result of the last scan. A small message appears when new rows are added.
  - Double-click the icon (or right-click > Open Production Database) to open the search window:
    Batch no / Color / Order search, Add new, Export (.xlsx), Import, Cart and PDF - the same screens as the phone app.

FIRST START
  1. Put the production Excel files in:  Documents\MN Production Files   (created automatically).
     Or right-click the tray icon > "Change watch folder..." and choose your own folder.
  2. The program already contains the 17,021 rows from the Jan-Aug and September files, so search works immediately.

TRAY MENU
  Open Production Database | Scan now | Pause/Resume scanning | Open watch folder | Change watch folder...
  Start with Windows (tick = on) | Open log file | Exit

WHERE THINGS ARE STORED   (folder  %APPDATA%\MNProduction)
  production.db   the database          config.json   settings          log.txt   what the program did
  backups\        backup_auto.db is replaced each time you import; imports also keep a dated backup

SETTINGS (config.json, edit with Notepad, then Exit and start the program again)
  watch_folders   list of folders to scan          recursive      true = also scan sub-folders
  scan_seconds    how often to look (default 60)    update_changed false = only add new rows, never update
  port            local address port (default 8765) notifications  false = no pop-up messages
  lan_access      true = phones on the same Wi-Fi can open  http://<this PC's IP>:8765   (Windows will ask to allow it)
  autostart       false = do not register "start with Windows"

HOW TO GET THE .EXE  (it must be built on Windows; the file is not included in this zip)
  Option 1 - on any Windows PC with Python 3.10+  (Python from python.org, tick "Add python.exe to PATH")
     Double-click  build_exe.bat . After a few minutes you get   dist\MN Production Database.exe
     Copy that single file anywhere (for example C:\MN Production) and double-click it once.
  Option 2 - GitHub builds it for you (no Python needed on your PC)
     Create a PRIVATE repository (the program contains your production data - never make it public),
     upload everything in this folder including the hidden .github folder, open the Actions tab,
     run "Build Windows EXE", then download the artifact "MN-Production-Database-exe".

GOOD TO KNOW
  - Windows may say "Windows protected your PC" because the program is not digitally signed:
    click "More info" > "Run anyway". Some antivirus tools also flag new unsigned programs; allow it.
  - If the icon is not visible, click the ^ arrow beside the clock and drag the icon onto the taskbar.
  - Excel locks a file that is open. The program reads a copy when needed; if a file still cannot be read the icon turns
    red and it retries on the next scan. Save the Excel file (Ctrl+S) so its changes are picked up.
  - Only sheets that have a BATCH NO column are read. Columns are taken relative to that header, like the web version.
  - To remove it: right-click the tray icon, untick "Start with Windows", choose Exit, delete the .exe,
    and (optional) delete the folder %APPDATA%\MNProduction.
  - The Google Sheet / GitHub phone app is a separate system. This Windows program keeps its own database on this PC.
