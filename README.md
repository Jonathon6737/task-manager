# Task Manager

A task manager for Windows written in PowerShell. It needs no installs and no admin rights: it uses only the Windows Forms library built into Windows.

## Run it

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\TaskManager.ps1
```

To keep your data somewhere else, such as a synced or shared folder, add `-DataFile` with a file or folder path:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\TaskManager.ps1 -DataFile "D:\Work\TaskManager.json"
```

You can also open the script in Notepad, copy everything, and paste it into a PowerShell window. It works in Windows PowerShell 5.1 and PowerShell 7 on Windows.

## Features

- **Tasks** in collapsible sections and subsections, with priorities (Critical, High, Normal, Low), due dates, details, snoozing, repeating tasks, and up/down arrows to move tasks between sections.
- **Weeks** that run Sunday to Saturday, with a week selector in the sidebar. When a new week starts, the app offers to carry over unfinished work.
- **Projects** with progress tracking.
- **Questions** with a "who to ask" field and an answer box.
- **On Leave** for recording AM, PM or all-day leave for each weekday.
- **Reports** for today, this week, last week, this month, last month or this year. **Copy report** puts a formatted version on the clipboard for Outlook, Word or Teams, plus plain text for Notepad. You can also export to CSV.
- **Daily briefing** of Critical and High tasks, shown at startup and at a set time (6 AM by default).
- **Comments** you can add to sections alongside tasks, and a **View / edit all details** window for any item.
- **Settings** for the briefing, what double-clicking does, and the snooze time.

## Your data

Everything is saved to `TaskManager.json` in your user folder (`%USERPROFILE%`), or to the `-DataFile` path if you give one. The data file is not part of this repo.

A backup is saved every day at 6 AM, in the same folder as the data file unless you choose another folder in **Settings**. The newest 60 are kept. **Settings** also has **Back up now** and **Restore from backup**.

## Reading the code

The comment block at the top of `TaskManager.ps1` explains how the script is organised, how the data is stored, and the PowerShell and Windows Forms quirks to know before changing it. Every function has a one-line comment saying what it does.
