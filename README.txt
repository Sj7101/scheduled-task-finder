SCHEDULED TASK FINDER
=====================

Searches the scheduled tasks on many Windows servers at once and lists the ones you're looking for,
for example: tasks with "ZL" in the name, tasks that run as a certain service account, tasks that
run every day, or tasks whose scripts mention certain text.


BEFORE YOU START
----------------
- Run it while logged in with an account that is an administrator on the servers you're checking.
- Keep all the files in this folder together.


QUICK START
-----------
1. Open servers.txt in Notepad and put in the server names, one per line. Save it.

2. Pick what to search for. Either:
     a) Use a ready-made search: drag one of the files from the "examples" folder
        onto Run-TaskFinder.bat.
   or
     b) Open config.json in Notepad, fill in what you're looking for (the notes in the
        file explain each setting), save it, then double-click Run-TaskFinder.bat.

3. A window shows what it's about to do. Press Enter to start (or close the window to cancel).

4. When it finishes, the results folder opens. Open Matches.csv in Excel.


READY-MADE SEARCHES (examples folder)
-------------------------------------
  find-vault-report.json          whatever sends the "ZL Vault Space Report" email
  tasks-named-zl.json             tasks with "ZL" in their name
  tasks-by-service-account.json   tasks that run as a given account (edit the account name first)
  scheduled-scripts.json          enabled tasks that run .bat/.ps1 scripts on a schedule
  failed-last-7-days.json         tasks that failed in the past week
  list-everything.json            every task on every server

To make your own: copy one, rename it (e.g. my-search.json), change it in Notepad, and drag it
onto Run-TaskFinder.bat. The file name is used to name the results folder.


THE RESULTS
-----------
Each run makes a new folder inside "Results", named with the date and search name.

  Matches.csv        THE ANSWER: one row per task that matched. Server, task name, account it
                     runs as, schedule, last run, last result, and the command it runs.
  Evidence.csv       (only for text searches) exactly which file and line the text was found on.
  TaskInventory.csv  every task on every server that was checked, matched or not.
  ServerStatus.csv   whether each server was checked OK.
  Problems.csv       servers that couldn't be reached or refused access, missing script files, etc.

If "Servers NOT checked" is more than 0 at the end, those servers were skipped (switched off,
firewall, or no permission). They are listed in ServerStatus.csv.


HOW THE FILTERS COMBINE
-----------------------
A task is listed only if it matches EVERY setting you filled in.
If one setting has several values, the task only has to match ONE of them.

  "RunAs": ["svc_a", "svc_b"],  "TriggerType": ["Daily"]
      = runs as svc_a OR svc_b,  AND  runs daily

Plain words mean "contains": "ZL" matches "ZL Nightly Report" and "Run-ZL-Cleanup".
You can use * as a wildcard if you need to: "*.bat" means "ends with .bat".


IF SOMETHING GOES WRONG
-----------------------
"The settings file has a typing mistake"
    Usually a missing comma at the end of a line, or a missing " around text.
    Compare with the examples. Lines starting with // are notes and can't cause problems.

"No servers to check" / "More than one server list is filled in"
    In config.json, fill in only one of ServerListPath, ComputerName or FromAD.

Lots of servers "unreachable" or "no access"
    Make sure you're logged in with an admin account for those servers.

The window flashes and closes
    Right-click Run-TaskFinder.bat > Edit, and check the file is still next to
    Find-ScheduledTask.ps1 and config.json.


FOR POWERSHELL USERS
--------------------
Every config setting is also a parameter with the same name, and the command line wins:
    .\Find-ScheduledTask.ps1 -ConfigPath .\examples\tasks-named-zl.json -RunAs svc_x
    .\Find-ScheduledTask.ps1 -NoConfig -ComputerName SRV01 -TaskName ZL -PassThru | Out-GridView
    .\Find-ScheduledTask.ps1 -CheckOnly        (checks the settings, scans nothing)
Get-Help .\Find-ScheduledTask.ps1 -Full has the details.
